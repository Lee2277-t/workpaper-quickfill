# -*- coding: utf-8 -*-
"""Word 模板批量替换与生成核心引擎（100% 离线，v3 全功能版）。

核心能力：
1. 直接操作 .docx 压缩包内的 XML（word/document.xml、页眉、页脚），未改动的部件
   原样拷贝字节，确保输出 Word 与模板格式 100% 一致。
2. 自动识别支持三级递进（智能自动模式）：
   - 黄色高亮自动识别（自动合并 Word 编辑产生的相邻碎片化高亮 <w:r>）
   - {{占位符}} 自动识别（支持跨 <w:r> 拆分）
   - 无高亮普通文档的「智能样本反推」（自动定位最匹配的 Excel 基准行并反推全部字段）
3. 支持「手动指定替换规则」（可独立运行，也可与自动识别结果叠加兜底），采用单遍
   非重叠最长优先区间匹配与跨 <w:r> 精准替换，保留起始 run 原样式，杜绝链式误替换。
4. 财审专业格式：保留前导零文本、空值自动填“无”、千分位金额、人民币财务大写、
   中文日期与标准日期（金额使用 Decimal + ROUND_HALF_UP 精确四舍五入）。
5. 审计高阶批量能力：
   - 一对多多行合并（按指定列分组，自动识别并克隆明细表格行）
   - 纯 XML 离线合并打印总档（全部合并打印版.docx）
   - Windows 本机 Word / WPS COM 批量导出 PDF（容错无崩溃）
   - 自动导出审计底稿级《发函控制清单.xlsx》
"""

from __future__ import annotations

import copy
import datetime as _dt
import json
import re
import sys
import zipfile
from dataclasses import asdict, dataclass, field
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Set, Tuple

import lxml.etree as ET
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NS = {"w": W_NS}

DEFAULT_HIGHLIGHT_COLORS: Tuple[str, ...] = ("yellow",)

# 透明跳过、不中断连续高亮片段的 Word XML 标记
TRANSPARENT_TAGS: Set[str] = {
    f"{{{W_NS}}}pPr",
    f"{{{W_NS}}}proofErr",
    f"{{{W_NS}}}bookmarkStart",
    f"{{{W_NS}}}bookmarkEnd",
    f"{{{W_NS}}}permStart",
    f"{{{W_NS}}}permEnd",
    f"{{{W_NS}}}commentRangeStart",
    f"{{{W_NS}}}commentRangeEnd",
    f"{{{W_NS}}}rPrChange",
}

FORMAT_OPTIONS: Dict[str, str] = {
    "text": "文本原样（保留前导零）",
    "text_or_wu": "文本原样（空值填“无”）",
    "number_2": "金额千分位（#,##0.00）",
    "number_plain_2": "普通两位小数（0.00）",
    "integer": "千分位整数（#,##0）",
    "rmb_upper": "人民币金额大写（壹万贰仟元整）",
    "date_cn": "中文日期（2026年12月15日）",
    "date_iso": "标准日期（2026-12-15）",
    "raw": "原始值不修剪",
}

FORMAT_LABELS_TO_CODE: Dict[str, str] = {v: k for k, v in FORMAT_OPTIONS.items()}

DETECTION_MODES: Dict[str, str] = {
    "auto": "智能自动（高亮 → 占位符 → 无高亮样本反推）",
    "highlight": "黄色高亮识别",
    "sample": "无高亮智能样本反推",
    "placeholder": "{{占位符}} 自动识别",
    "manual": "仅手动指定替换",
}

DETECTION_LABELS_TO_CODE: Dict[str, str] = {v: k for k, v in DETECTION_MODES.items()}

RULE_SOURCE_LABELS: Dict[str, str] = {
    "highlight": "黄色高亮",
    "sample": "智能样本",
    "placeholder": "占位符",
    "manual": "手动指定",
}

_PREFIX_RE = re.compile(r"^([^\d\s:：]*[\u4e00-\u9fffA-Za-z][^:：]{0,20}[：:])(.+)$")
_COMMA_AMOUNT_RE = re.compile(r"^-?\d{1,3}(?:,\d{3})+\.\d{2}$")
_PLAIN_AMOUNT_RE = re.compile(r"^-?\d+\.\d{2}$")
_PLACEHOLDER_RE = re.compile(r"\{([^{}]+)\}")
_DOUBLE_PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
_INVALID_FILENAME_CHARS_RE = re.compile(r'[\\/:*?"<>|\r\n\t]+')
_DATE_YMD_RE = re.compile(
    r"^\s*(\d{4})\s*[-/\.年]\s*(\d{1,2})\s*[-/\.月]\s*(\d{1,2})\s*日?(?:\s+\d{1,2}:\d{1,2}(?::\d{1,2})?)?\s*$"
)
_DATE_COMPACT_RE = re.compile(r"^\s*(\d{4})(\d{2})(\d{2})\s*$")

_CN_DIGITS = "零壹贰叁肆伍陆柒捌玖"
_CN_SMALL_UNITS = ("", "拾", "佰", "仟")
_CN_SECTION_UNITS = ("", "万", "亿", "万亿")

# 样本反推时跳过的高频噪声短词（避免误伤正文固定文字）
_SAMPLE_NOISE_TEXTS: Set[str] = {
    "无",
    "否",
    "是",
    "活期",
    "定期",
    "正常",
    "完成",
    "人民币",
    "CNY",
    "RMB",
    "元",
    "0",
    "1",
    "-",
    "--",
    "/",
}

_PREFERRED_HEADER_KEYWORDS: Tuple[str, ...] = (
    "余额",
    "金额",
    "单位",
    "公司",
    "名称",
    "客户",
    "抬头",
    "银行",
    "账号",
    "卡号",
    "索引",
    "编号",
    "日期",
    "合同",
)
_AUXILIARY_HEADER_KEYWORDS: Tuple[str, ...] = (
    "差异",
    "核对",
    "完成",
    "状态",
    "备注",
    "旧名",
    "说明",
    "辅助",
)


@dataclass
class HighlightSlot:
    """模板中识别出的一个黄色高亮替换槽位。"""

    slot_id: int
    part_name: str
    location: str
    original_text: str
    prefix: str
    sample_value: str
    run_count: int = 1


@dataclass
class FieldMapping:
    """单个黄色高亮槽位到 Excel 列的映射规则。"""

    slot_id: int
    part_name: str
    location: str
    original_text: str
    prefix: str = ""
    suffix: str = ""
    column: str = ""
    fmt: str = "text"
    enabled: bool = True

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "FieldMapping":
        fmt = str(data.get("fmt", "text"))
        if fmt not in FORMAT_OPTIONS:
            fmt = "text"
        return cls(
            slot_id=int(data.get("slot_id", 0)),
            part_name=str(data.get("part_name", "word/document.xml")),
            location=str(data.get("location", "")),
            original_text=str(data.get("original_text", "")),
            prefix=str(data.get("prefix", "")),
            suffix=str(data.get("suffix", "")),
            column=str(data.get("column", "")),
            fmt=fmt,
            enabled=bool(data.get("enabled", True)),
        )


@dataclass
class TextReplaceRule:
    """基于模板文本查找的替换规则（支持智能样本反推、占位符识别与手动指定替换）。"""

    find_text: str
    column: str = ""
    fmt: str = "text"
    prefix: str = ""
    suffix: str = ""
    enabled: bool = True
    source: str = "manual"  # "sample" | "placeholder" | "manual"
    match_count: int = 0
    locations: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "find_text": self.find_text,
            "column": self.column,
            "fmt": self.fmt,
            "prefix": self.prefix,
            "suffix": self.suffix,
            "enabled": self.enabled,
            "source": self.source,
            "match_count": self.match_count,
            "locations": list(self.locations),
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "TextReplaceRule":
        fmt = str(data.get("fmt", "text"))
        if fmt not in FORMAT_OPTIONS:
            fmt = "text"
        source = str(data.get("source", "manual"))
        if source not in ("sample", "placeholder", "manual"):
            source = "manual"
        locs = data.get("locations") or []
        return cls(
            find_text=str(data.get("find_text", "")),
            column=str(data.get("column", "")),
            fmt=fmt,
            prefix=str(data.get("prefix", "")),
            suffix=str(data.get("suffix", "")),
            enabled=bool(data.get("enabled", True)),
            source=source,
            match_count=int(data.get("match_count", 0)),
            locations=[str(x) for x in locs],
        )


@dataclass
class AutoDetectResult:
    """统一自动识别返回结果（整合高亮槽位、占位符与无高亮样本反推）。"""

    resolved_mode: str  # "highlight" | "placeholder" | "sample" | "manual"
    slots: List[HighlightSlot] = field(default_factory=list)
    mappings: List[FieldMapping] = field(default_factory=list)
    text_rules: List[TextReplaceRule] = field(default_factory=list)
    sample_row_number: Optional[int] = None
    summary_message: str = ""


@dataclass
class ExcelRow:
    """Excel 清单中的一行有效数据。"""

    row_number: int
    hidden: bool
    values: Dict[str, Any]
    display_values: Dict[str, str]


@dataclass
class ExcelDataset:
    """从 Excel 工作表加载的数据集。"""

    sheet_names: List[str]
    active_sheet: str
    header_row: int
    headers: List[str]
    rows: List[ExcelRow]
    visible_count: int
    hidden_count: int


@dataclass
class GenerationConfig:
    """批量生成任务配置（支持高亮/自动/手动规则、一对多合并、合并打印、PDF与控制清单）。"""

    template_path: str
    excel_path: str
    output_dir: str
    mappings: List[FieldMapping] = field(default_factory=list)
    text_rules: List[TextReplaceRule] = field(default_factory=list)
    sheet_name: Optional[str] = None
    header_row: int = 1
    filename_pattern: str = "{索引号}_{单位名称-最新名称}"
    group_by_column: str = ""
    merge_group_columns: List[str] = field(default_factory=list)
    skip_hidden_rows: bool = False
    remove_highlights: bool = True
    selected_row_numbers: Optional[Set[int]] = None
    overwrite: bool = True
    highlight_colors: Tuple[str, ...] = DEFAULT_HIGHLIGHT_COLORS
    export_merged_print_docx: bool = False
    merged_print_filename: str = "全部合并打印版.docx"
    export_pdf: bool = False
    export_ledger: bool = False
    ledger_filename: str = "发函控制清单.xlsx"


@dataclass
class GenerationItemResult:
    """单份文档的生成结果（一对多合并时可能对应多条 Excel 行）。"""

    row_number: int
    output_path: str
    status: str  # "ok" | "error"
    message: str
    replaced_slots: int = 0
    replaced_text_hits: int = 0
    removed_highlights: int = 0
    row_numbers: List[int] = field(default_factory=list)
    merged_count: int = 1
    pdf_path: str = ""


@dataclass
class PdfExportSummary:
    """批量 Word 转 PDF 汇总结果。"""

    total: int = 0
    succeeded: int = 0
    failed: int = 0
    engine_name: str = ""
    pdf_dir: str = ""
    pdf_paths: Dict[str, str] = field(default_factory=dict)
    errors: List[str] = field(default_factory=list)


@dataclass
class GenerationSummary:
    """整批生成任务的汇总结果。"""

    total: int
    succeeded: int
    failed: int
    output_dir: str
    items: List[GenerationItemResult] = field(default_factory=list)
    merged_print_path: str = ""
    pdf_dir: str = ""
    pdf_succeeded: int = 0
    pdf_failed: int = 0
    pdf_engine: str = ""
    pdf_error: str = ""
    ledger_path: str = ""


# ----------------------------------------------------------------------
# 财审专业格式转换：人民币财务大写、中文/标准日期、空值填“无”
# ----------------------------------------------------------------------
def _section_to_cn_upper(section: int) -> str:
    """将 0~9999 的整数段转换为中文财务大写。"""
    if section == 0:
        return ""
    parts: List[str] = []
    zero_pending = False
    for unit_idx in range(3, -1, -1):
        divisor = 10 ** unit_idx
        digit = (section // divisor) % 10
        if digit == 0:
            if parts:
                zero_pending = True
        else:
            if zero_pending:
                parts.append("零")
                zero_pending = False
            parts.append(_CN_DIGITS[digit] + _CN_SMALL_UNITS[unit_idx])
    return "".join(parts)


def rmb_to_chinese_upper(amount: Decimal) -> str:
    """按中国财务规范将金额转换为人民币大写（如 33037.31 -> 叁万叁仟零叁拾柒元叁角壹分）。"""
    q = amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if q == Decimal("0.00"):
        return "零元整"

    negative = q < 0
    if negative:
        q = -q

    total_cents = int((q * 100).to_integral_value(rounding=ROUND_HALF_UP))
    yuan = total_cents // 100
    jiao = (total_cents // 10) % 10
    fen = total_cents % 10

    int_str = ""
    if yuan > 0:
        sections: List[int] = []
        rem = yuan
        while rem > 0:
            sections.append(rem % 10000)
            rem //= 10000

        parts: List[str] = []
        need_zero = False
        for sec_idx in range(len(sections) - 1, -1, -1):
            sec_val = sections[sec_idx]
            if sec_val == 0:
                if parts:
                    need_zero = True
                continue
            if parts and (need_zero or sec_val < 1000):
                parts.append("零")
            need_zero = False
            unit = _CN_SECTION_UNITS[sec_idx] if sec_idx < len(_CN_SECTION_UNITS) else ""
            parts.append(_section_to_cn_upper(sec_val) + unit)
        int_str = "".join(parts) + "元"

    if jiao == 0 and fen == 0:
        frac_str = "整"
    elif jiao > 0 and fen == 0:
        frac_str = f"{_CN_DIGITS[jiao]}角整"
    elif jiao == 0 and fen > 0:
        frac_str = (f"零{_CN_DIGITS[fen]}分" if int_str else f"{_CN_DIGITS[fen]}分")
    else:
        frac_str = f"{_CN_DIGITS[jiao]}角{_CN_DIGITS[fen]}分"

    return ("负" if negative else "") + int_str + frac_str


def _parse_date_value(raw_val: Any) -> Optional[Tuple[int, int, int]]:
    """尝试从 datetime/date/Excel序列号/常见日期字符串中解析 (年, 月, 日)。"""
    if raw_val is None or isinstance(raw_val, bool):
        return None
    if isinstance(raw_val, _dt.datetime):
        return raw_val.year, raw_val.month, raw_val.day
    if isinstance(raw_val, _dt.date):
        return raw_val.year, raw_val.month, raw_val.day

    if isinstance(raw_val, (int, float, Decimal)):
        try:
            num = int(Decimal(str(raw_val)))
        except InvalidOperation:
            return None
        # 8 位紧凑整数日期如 20261215
        if 19000101 <= num <= 29991231:
            y, m, d = num // 10000, (num // 100) % 100, num % 100
            try:
                _dt.date(y, m, d)
                return y, m, d
            except ValueError:
                pass
        # Excel 序列日期（1900 日期系统）
        if 1 <= num <= 2958465:
            dt = _dt.date(1899, 12, 30) + _dt.timedelta(days=num)
            return dt.year, dt.month, dt.day
        return None

    text = str(raw_val).strip()
    if not text:
        return None

    m = _DATE_YMD_RE.match(text)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            _dt.date(y, mo, d)
            return y, mo, d
        except ValueError:
            return None

    m2 = _DATE_COMPACT_RE.match(text)
    if m2:
        y, mo, d = int(m2.group(1)), int(m2.group(2)), int(m2.group(3))
        try:
            _dt.date(y, mo, d)
            return y, mo, d
        except ValueError:
            return None

    return None


def format_value(raw_val: Any, fmt: str = "text") -> str:
    """按指定格式将单元格值转换为填入 Word 的文本。"""
    if raw_val is None:
        return "无" if fmt == "text_or_wu" else ""

    if fmt == "raw":
        return str(raw_val)

    if fmt == "text_or_wu":
        res = format_value(raw_val, "text")
        return res if res else "无"

    if fmt in ("date_cn", "date_iso"):
        parsed = _parse_date_value(raw_val)
        if parsed is None:
            return format_value(raw_val, "text")
        y, m, d = parsed
        if fmt == "date_cn":
            return f"{y}年{m}月{d}日"
        return f"{y:04d}-{m:02d}-{d:02d}"

    if fmt in ("number_2", "number_plain_2", "integer", "rmb_upper"):
        if isinstance(raw_val, bool):
            return str(raw_val)
        cleaned = str(raw_val).replace(",", "").replace("￥", "").replace("¥", "").strip()
        if not cleaned:
            return ""
        try:
            dec = Decimal(cleaned)
        except InvalidOperation:
            return str(raw_val).strip()

        if fmt == "number_2":
            q = dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            return f"{q:,.2f}"
        if fmt == "number_plain_2":
            q = dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            return f"{q:.2f}"
        if fmt == "integer":
            q = dec.quantize(Decimal("1"), rounding=ROUND_HALF_UP)
            return f"{q:,.0f}"
        if fmt == "rmb_upper":
            return rmb_to_chinese_upper(dec)

    if isinstance(raw_val, str):
        return raw_val.strip()
    if isinstance(raw_val, bool):
        return str(raw_val)
    if isinstance(raw_val, _dt.datetime):
        return raw_val.strftime("%Y-%m-%d")
    if isinstance(raw_val, _dt.date):
        return raw_val.strftime("%Y-%m-%d")
    if isinstance(raw_val, int):
        return str(raw_val)
    if isinstance(raw_val, float):
        if raw_val.is_integer():
            return str(int(raw_val))
        dec = Decimal(str(raw_val)).normalize()
        return format(dec, "f")
    return str(raw_val).strip()


# ----------------------------------------------------------------------
# Word XML 解析与扫描
# ----------------------------------------------------------------------
def _list_target_xml_parts(namelist: Sequence[str]) -> List[str]:
    """按固定顺序返回需要处理的 Word XML 部件列表。"""
    parts: List[str] = []
    if "word/document.xml" in namelist:
        parts.append("word/document.xml")
    headers = sorted(n for n in namelist if re.fullmatch(r"word/header\d+\.xml", n))
    footers = sorted(n for n in namelist if re.fullmatch(r"word/footer\d+\.xml", n))
    parts.extend(headers)
    parts.extend(footers)
    return parts


def _part_display_prefix(part_name: str) -> str:
    if part_name == "word/document.xml":
        return "正文"
    m_h = re.fullmatch(r"word/header(\d+)\.xml", part_name)
    if m_h:
        return f"页眉{m_h.group(1)}"
    m_f = re.fullmatch(r"word/footer(\d+)\.xml", part_name)
    if m_f:
        return f"页脚{m_f.group(1)}"
    return part_name


def _run_matches_highlight(run_el: ET._Element, color_set: Set[str]) -> bool:
    rpr = run_el.find(f"{{{W_NS}}}rPr")
    if rpr is None:
        return False
    hl = rpr.find(f"{{{W_NS}}}highlight")
    if hl is None:
        return False
    val = (hl.get(f"{{{W_NS}}}val") or "").strip().lower()
    return val in color_set


def _run_has_break_or_non_text(run_el: ET._Element) -> bool:
    break_tags = {
        f"{{{W_NS}}}br",
        f"{{{W_NS}}}cr",
        f"{{{W_NS}}}tab",
        f"{{{W_NS}}}drawing",
        f"{{{W_NS}}}pict",
    }
    return any(child.tag in break_tags for child in run_el)


def _run_text(run_el: ET._Element) -> str:
    return "".join(t.text or "" for t in run_el.findall(f"{{{W_NS}}}t"))


def _split_prefix_and_sample(text: str) -> Tuple[str, str]:
    stripped = text.strip()
    m = _PREFIX_RE.match(stripped)
    if m:
        return m.group(1), m.group(2).strip()
    return "", stripped


def _build_paragraph_locations(root: ET._Element, part_name: str) -> Dict[ET._Element, str]:
    locations: Dict[ET._Element, str] = {}
    prefix = _part_display_prefix(part_name)
    body = root.find(f"{{{W_NS}}}body")
    container = body if body is not None else root

    body_p_idx = 0
    table_idx = 0

    def walk_table(tbl_el: ET._Element, tbl_label: str) -> None:
        r_idx = 0
        for child in tbl_el:
            if child.tag == f"{{{W_NS}}}tr":
                r_idx += 1
                c_idx = 0
                for tc in child:
                    if tc.tag == f"{{{W_NS}}}tc":
                        c_idx += 1
                        sub_tbl_idx = 0
                        for tc_child in tc:
                            if tc_child.tag == f"{{{W_NS}}}p":
                                locations[tc_child] = f"{tbl_label} 第{r_idx}行第{c_idx}列"
                            elif tc_child.tag == f"{{{W_NS}}}tbl":
                                sub_tbl_idx += 1
                                walk_table(tc_child, f"{tbl_label}-内嵌表{sub_tbl_idx}")

    for child in container:
        if child.tag == f"{{{W_NS}}}p":
            body_p_idx += 1
            locations[child] = f"{prefix} 第{body_p_idx}段"
        elif child.tag == f"{{{W_NS}}}tbl":
            table_idx += 1
            walk_table(
                child,
                f"表格{table_idx}" if part_name == "word/document.xml" else f"{prefix}-表格{table_idx}",
            )

    fallback_idx = 0
    for p in root.xpath(".//w:p", namespaces=NS):
        if p not in locations:
            fallback_idx += 1
            locations[p] = f"{prefix} 其他区域第{fallback_idx}段"

    return locations


def _collect_direct_paragraph_text_nodes(p_el: ET._Element) -> List[ET._Element]:
    result: List[ET._Element] = []
    p_tag = f"{{{W_NS}}}p"
    t_tag = f"{{{W_NS}}}t"

    def walk(node: ET._Element) -> None:
        for child in node:
            if child.tag == p_tag:
                continue
            if child.tag == t_tag:
                result.append(child)
            else:
                walk(child)

    walk(p_el)
    return result


def _extract_paragraph_texts(docx_path: str) -> List[Tuple[str, str, str]]:
    path = Path(docx_path)
    if not path.is_file():
        raise FileNotFoundError(f"找不到 Word 模板文件：{docx_path}")

    items: List[Tuple[str, str, str]] = []
    with zipfile.ZipFile(path, "r") as zin:
        for part_name in _list_target_xml_parts(zin.namelist()):
            root = ET.fromstring(zin.read(part_name))
            locations = _build_paragraph_locations(root, part_name)
            for p in root.xpath(".//w:p", namespaces=NS):
                t_nodes = _collect_direct_paragraph_text_nodes(p)
                text = "".join(t.text or "" for t in t_nodes)
                if text.strip():
                    items.append((part_name, locations.get(p, _part_display_prefix(part_name)), text))
    return items


def extract_template_text_snippets(docx_path: str, max_items: int = 200) -> List[Tuple[str, str]]:
    """提取模板中可读文本片段，供界面「从模板选词」辅助建立手动替换规则。"""
    paragraphs = _extract_paragraph_texts(docx_path)
    snippets: List[Tuple[str, str]] = []
    seen: Set[str] = set()

    for _part, loc, raw_text in paragraphs:
        cleaned = raw_text.strip()
        if not cleaned or len(cleaned) > 120:
            continue
        if cleaned not in seen:
            seen.add(cleaned)
            snippets.append((loc, cleaned))
            if len(snippets) >= max_items:
                break
        prefix, sample_val = _split_prefix_and_sample(cleaned)
        if prefix and sample_val and sample_val not in seen:
            seen.add(sample_val)
            snippets.append((loc, sample_val))
            if len(snippets) >= max_items:
                break

    return snippets


def _extract_highlight_run_groups_in_element(
    container: ET._Element,
    highlight_colors: Iterable[str] = DEFAULT_HIGHLIGHT_COLORS,
) -> List[Tuple[ET._Element, List[ET._Element], str]]:
    """在指定 XML 容器（整个文档或某个 <w:tr>）内提取连续高亮 <w:r> 分组。"""
    color_set = {c.strip().lower() for c in highlight_colors if c.strip()}
    groups: List[Tuple[ET._Element, List[ET._Element], str]] = []

    for p in container.xpath(".//w:p", namespaces=NS):
        current: List[ET._Element] = []

        def flush() -> None:
            if not current:
                return
            merged = "".join(_run_text(r) for r in current)
            if merged.strip():
                groups.append((p, list(current), merged))
            current.clear()

        for child in p:
            if child.tag in TRANSPARENT_TAGS:
                continue
            if child.tag == f"{{{W_NS}}}r":
                if (
                    _run_matches_highlight(child, color_set)
                    and not _run_has_break_or_non_text(child)
                    and child.findall(f"{{{W_NS}}}t")
                ):
                    current.append(child)
                else:
                    flush()
            else:
                flush()
        flush()

    return groups


def _extract_highlight_run_groups(
    root: ET._Element,
    part_name: str,
    highlight_colors: Iterable[str] = DEFAULT_HIGHLIGHT_COLORS,
) -> List[Tuple[str, List[ET._Element], str]]:
    locations = _build_paragraph_locations(root, part_name)
    raw_groups = _extract_highlight_run_groups_in_element(root, highlight_colors)
    return [
        (locations.get(p, _part_display_prefix(part_name)), runs, merged)
        for p, runs, merged in raw_groups
    ]


def scan_docx_highlights(
    docx_path: str,
    highlight_colors: Iterable[str] = DEFAULT_HIGHLIGHT_COLORS,
) -> List[HighlightSlot]:
    """扫描 Word 模板中所有黄色高亮区域，返回槽位列表。"""
    path = Path(docx_path)
    if not path.is_file():
        raise FileNotFoundError(f"找不到 Word 模板文件：{docx_path}")

    slots: List[HighlightSlot] = []
    slot_id = 0
    with zipfile.ZipFile(path, "r") as zin:
        for part_name in _list_target_xml_parts(zin.namelist()):
            root = ET.fromstring(zin.read(part_name))
            groups = _extract_highlight_run_groups(root, part_name, highlight_colors)
            for loc, runs, merged_text in groups:
                prefix, sample_val = _split_prefix_and_sample(merged_text)
                slots.append(
                    HighlightSlot(
                        slot_id=slot_id,
                        part_name=part_name,
                        location=loc,
                        original_text=merged_text,
                        prefix=prefix,
                        sample_value=sample_val,
                        run_count=len(runs),
                    )
                )
                slot_id += 1

    return slots


# ----------------------------------------------------------------------
# Excel 清单加载与自动识别映射
# ----------------------------------------------------------------------
def load_excel_sheets(excel_path: str) -> List[str]:
    path = Path(excel_path)
    if not path.is_file():
        raise FileNotFoundError(f"找不到 Excel 清单文件：{excel_path}")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def load_excel_data(
    excel_path: str,
    sheet_name: Optional[str] = None,
    header_row: int = 1,
) -> ExcelDataset:
    path = Path(excel_path)
    if not path.is_file():
        raise FileNotFoundError(f"找不到 Excel 清单文件：{excel_path}")
    if header_row < 1:
        raise ValueError("表头行号必须大于等于 1")

    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        sheet_names = list(wb.sheetnames)
        if not sheet_names:
            raise ValueError("Excel 文件中没有任何工作表")
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            active_sheet = sheet_name
        else:
            ws = wb.active
            active_sheet = ws.title

        max_col = ws.max_column or 0
        max_row = ws.max_row or 0

        col_indices: List[int] = []
        raw_headers: Dict[int, str] = {}
        for c in range(1, max_col + 1):
            hdr_val = ws.cell(header_row, c).value
            hdr_text = format_value(hdr_val, "text") if hdr_val is not None else ""
            has_data = bool(hdr_text)
            if not has_data:
                for r in range(header_row + 1, max_row + 1):
                    v = ws.cell(r, c).value
                    if v is not None and str(v).strip() != "":
                        has_data = True
                        break
            if has_data:
                col_indices.append(c)
                raw_headers[c] = hdr_text or f"列{get_column_letter(c)}"

        headers: List[str] = []
        col_to_header: Dict[int, str] = {}
        seen_counts: Dict[str, int] = {}
        for c in col_indices:
            base = raw_headers[c]
            cnt = seen_counts.get(base, 0) + 1
            seen_counts[base] = cnt
            unique_name = base if cnt == 1 else f"{base}({cnt})"
            headers.append(unique_name)
            col_to_header[c] = unique_name

        rows: List[ExcelRow] = []
        visible_count = 0
        hidden_count = 0

        for r in range(header_row + 1, max_row + 1):
            values: Dict[str, Any] = {}
            display_values: Dict[str, str] = {}
            non_empty = False
            for c in col_indices:
                h_name = col_to_header[c]
                val = ws.cell(r, c).value
                values[h_name] = val
                disp = format_value(val, "text")
                display_values[h_name] = disp
                if disp != "":
                    non_empty = True
            if not non_empty:
                continue

            is_hidden = bool(ws.row_dimensions[r].hidden)
            if is_hidden:
                hidden_count += 1
            else:
                visible_count += 1

            rows.append(
                ExcelRow(
                    row_number=r,
                    hidden=is_hidden,
                    values=values,
                    display_values=display_values,
                )
            )

        return ExcelDataset(
            sheet_names=sheet_names,
            active_sheet=active_sheet,
            header_row=header_row,
            headers=headers,
            rows=rows,
            visible_count=visible_count,
            hidden_count=hidden_count,
        )
    finally:
        wb.close()


def _infer_format_from_sample(sample_value: str) -> str:
    s = sample_value.strip()
    if _COMMA_AMOUNT_RE.match(s):
        return "number_2"
    if _PLAIN_AMOUNT_RE.match(s):
        return "number_plain_2"
    return "text"


def _compute_header_quality_scores(dataset: ExcelDataset) -> Dict[str, Tuple[int, int, int]]:
    total_rows = max(len(dataset.rows), 1)
    scores: Dict[str, Tuple[int, int, int]] = {}
    for idx, header in enumerate(dataset.headers):
        non_empty_cnt = sum(
            1 for r in dataset.rows if r.display_values.get(header, "") != ""
        )
        kw_bonus = 0
        if any(k in header for k in _PREFERRED_HEADER_KEYWORDS):
            kw_bonus += 2
        if any(k in header for k in _AUXILIARY_HEADER_KEYWORDS):
            kw_bonus -= 2
        fill_ratio = int(non_empty_cnt * 100 / total_rows)
        scores[header] = (kw_bonus, fill_ratio, -idx)
    return scores


def _match_column_by_sample_rows(
    sample_value: str,
    dataset: ExcelDataset,
) -> Tuple[Optional[str], Optional[str]]:
    target = sample_value.strip()
    if not target or not dataset.rows:
        return None, None

    sample_rows = dataset.rows[:10]
    inferred_fmt = _infer_format_from_sample(target)
    quality = _compute_header_quality_scores(dataset)

    target_dec: Optional[Decimal] = None
    cleaned_num = target.replace(",", "").replace("￥", "").replace("¥", "").strip()
    if re.fullmatch(r"-?\d+(?:\.\d+)?", cleaned_num):
        if "." in cleaned_num or "," in target:
            try:
                target_dec = Decimal(cleaned_num)
            except InvalidOperation:
                target_dec = None

    for row in sample_rows:
        text_matches = [
            header
            for header in dataset.headers
            if row.display_values.get(header, "") == target
        ]
        if text_matches:
            best = max(text_matches, key=lambda h: quality[h])
            return best, inferred_fmt

        if target_dec is not None:
            num_matches: List[str] = []
            target_q = target_dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            for header in dataset.headers:
                raw_val = row.values.get(header)
                if raw_val is None or isinstance(raw_val, bool):
                    continue
                if isinstance(raw_val, (int, float, Decimal)):
                    try:
                        cell_dec = Decimal(str(raw_val)).quantize(
                            Decimal("0.01"), rounding=ROUND_HALF_UP
                        )
                        if cell_dec == target_q:
                            num_matches.append(header)
                    except InvalidOperation:
                        pass
            if num_matches:
                best = max(num_matches, key=lambda h: quality[h])
                return best, inferred_fmt if inferred_fmt != "text" else "number_2"

    return None, None


def _match_column_by_keywords_text(
    context: str,
    headers: Sequence[str],
    default_fmt: str = "text",
) -> Tuple[Optional[str], str]:
    rules: List[Tuple[Tuple[str, ...], Tuple[str, ...], str]] = [
        (("索引", "编号"), ("索引", "编号"), "text"),
        (("余额", "金额"), ("余额", "金额"), "number_2"),
        (("账号", "卡号"), ("账号", "卡号"), "text"),
        (("抬头", "收件", "分行", "支行", "银行"), ("抬头", "银行", "收件"), "text"),
        (("被审计", "单位", "公司", "企业", "有限", "合伙", "名称"), ("单位", "公司", "名称", "客户"), "text"),
        (("日期", "时间"), ("日期", "时间"), "date_cn"),
    ]
    for ctx_kws, hdr_kws, fmt in rules:
        if any(k in context for k in ctx_kws):
            for h in headers:
                if any(hk in h for hk in hdr_kws):
                    return h, fmt
    return None, default_fmt


def _match_column_by_keywords(
    slot: HighlightSlot,
    headers: Sequence[str],
) -> Tuple[Optional[str], str]:
    context = f"{slot.prefix} {slot.sample_value} {slot.location}"
    return _match_column_by_keywords_text(
        context, headers, _infer_format_from_sample(slot.sample_value)
    )


def auto_map_fields(
    slots: Sequence[HighlightSlot],
    dataset: ExcelDataset,
) -> List[FieldMapping]:
    mappings: List[FieldMapping] = []
    for slot in slots:
        col, fmt = _match_column_by_sample_rows(slot.sample_value, dataset)
        if not col:
            col, fmt = _match_column_by_keywords(slot, dataset.headers)
        if not fmt:
            fmt = _infer_format_from_sample(slot.sample_value)

        mappings.append(
            FieldMapping(
                slot_id=slot.slot_id,
                part_name=slot.part_name,
                location=slot.location,
                original_text=slot.original_text,
                prefix=slot.prefix,
                suffix="",
                column=col or "",
                fmt=fmt,
                enabled=bool(col),
            )
        )
    return mappings


def scan_docx_placeholders(
    docx_path: str,
    dataset: Optional[ExcelDataset] = None,
) -> List[TextReplaceRule]:
    paragraphs = _extract_paragraph_texts(docx_path)
    found_order: List[str] = []
    hit_counts: Dict[str, int] = {}
    hit_locs: Dict[str, List[str]] = {}
    inner_names: Dict[str, str] = {}

    for _part, loc, text in paragraphs:
        for m in _DOUBLE_PLACEHOLDER_RE.finditer(text):
            token = m.group(0)
            inner = m.group(1).strip()
            if token not in hit_counts:
                found_order.append(token)
                hit_counts[token] = 0
                hit_locs[token] = []
                inner_names[token] = inner
            hit_counts[token] += 1
            if loc not in hit_locs[token]:
                hit_locs[token].append(loc)

    headers = dataset.headers if dataset is not None else []
    rules: List[TextReplaceRule] = []
    for token in found_order:
        inner = inner_names[token]
        matched_col = ""
        fmt = "text"

        if headers:
            if inner in headers:
                matched_col = inner
            else:
                sub_hits = [h for h in headers if inner in h or h in inner]
                if sub_hits:
                    matched_col = sub_hits[0]
                else:
                    kw_col, kw_fmt = _match_column_by_keywords_text(inner, headers, "text")
                    if kw_col:
                        matched_col = kw_col
                        fmt = kw_fmt
            if matched_col and any(k in matched_col or k in inner for k in ("余额", "金额")):
                fmt = "number_2"

        rules.append(
            TextReplaceRule(
                find_text=token,
                column=matched_col,
                fmt=fmt,
                prefix="",
                suffix="",
                enabled=bool(matched_col),
                source="placeholder",
                match_count=hit_counts[token],
                locations=hit_locs[token],
            )
        )

    return rules


def _build_row_sample_candidates(
    row: ExcelRow,
    dataset: ExcelDataset,
    header_quality: Dict[str, Tuple[int, int, int]],
) -> List[Tuple[str, str, str]]:
    best_by_text: Dict[str, Tuple[str, str, Tuple[int, int, int, int]]] = {}

    def register(candidate_text: str, header: str, fmt: str, fmt_rank: int) -> None:
        cleaned = candidate_text.strip()
        if not cleaned or cleaned in _SAMPLE_NOISE_TEXTS:
            return
        if len(cleaned) < 2:
            return
        if re.fullmatch(r"-?\d{1,3}", cleaned):
            return

        hq = header_quality[header]
        prio = (hq[0], hq[1], fmt_rank, hq[2])
        prev = best_by_text.get(cleaned)
        if prev is None or prio > prev[2]:
            best_by_text[cleaned] = (header, fmt, prio)

    for header in dataset.headers:
        raw_val = row.values.get(header)
        if raw_val is None or isinstance(raw_val, bool):
            continue

        if isinstance(raw_val, (int, float, Decimal)):
            dec = Decimal(str(raw_val))
            num2 = format_value(raw_val, "number_2")
            plain2 = format_value(raw_val, "number_plain_2")
            register(num2, header, "number_2", 3)
            register(plain2, header, "number_plain_2", 2)
            if dec == dec.to_integral_value() and abs(dec) >= Decimal("1000"):
                register(format_value(raw_val, "integer"), header, "integer", 1)
            disp = row.display_values.get(header, "")
            if len(disp) >= 4:
                register(disp, header, "text", 0)
        else:
            disp = row.display_values.get(header, "")
            if disp:
                fmt = _infer_format_from_sample(disp)
                register(disp, header, fmt, 2)

    candidates = [(text, info[0], info[1]) for text, info in best_by_text.items()]
    candidates.sort(key=lambda item: len(item[0]), reverse=True)
    return candidates


def _find_non_overlapping_hits(
    text: str,
    find_texts_desc: Sequence[str],
) -> List[Tuple[int, int, str]]:
    occupied: List[Tuple[int, int]] = []
    hits: List[Tuple[int, int, str]] = []

    for needle in find_texts_desc:
        if not needle or needle not in text:
            continue
        start = 0
        n_len = len(needle)
        while True:
            pos = text.find(needle, start)
            if pos == -1:
                break
            end = pos + n_len
            if not any(not (end <= o_s or pos >= o_e) for o_s, o_e in occupied):
                occupied.append((pos, end))
                hits.append((pos, end, needle))
            start = pos + n_len

    hits.sort(key=lambda h: h[0])
    return hits


def detect_sample_row_and_rules(
    docx_path: str,
    dataset: ExcelDataset,
    sample_row_number: Optional[int] = None,
) -> Tuple[Optional[int], List[TextReplaceRule]]:
    if not dataset.rows:
        return None, []

    paragraphs = _extract_paragraph_texts(docx_path)
    if not paragraphs:
        return None, []

    full_joined = "\n".join(text for _p, _loc, text in paragraphs)
    header_quality = _compute_header_quality_scores(dataset)

    if sample_row_number is not None:
        candidate_rows = [r for r in dataset.rows if r.row_number == sample_row_number]
        if not candidate_rows:
            candidate_rows = dataset.rows
    else:
        candidate_rows = dataset.rows

    best_row: Optional[ExcelRow] = None
    best_score: Tuple[int, int, int] = (0, 0, 0)
    best_rules: List[TextReplaceRule] = []

    for row_idx, row in enumerate(candidate_rows):
        candidates = _build_row_sample_candidates(row, dataset, header_quality)
        present = [c for c in candidates if c[0] in full_joined]
        if not present:
            continue

        cand_by_text = {c[0]: (c[1], c[2]) for c in present}
        needles_desc = [c[0] for c in present]

        hit_counts: Dict[str, int] = {}
        hit_locs: Dict[str, List[str]] = {}
        first_order: Dict[str, int] = {}
        order_seq = 0

        for _part, loc, para_text in paragraphs:
            hits = _find_non_overlapping_hits(para_text, needles_desc)
            for _s, _e, needle in hits:
                if needle not in hit_counts:
                    hit_counts[needle] = 0
                    hit_locs[needle] = []
                    first_order[needle] = order_seq
                    order_seq += 1
                hit_counts[needle] += 1
                if loc not in hit_locs[needle]:
                    hit_locs[needle].append(loc)

        if not hit_counts:
            continue

        matched_cols = {cand_by_text[n][0] for n in hit_counts}
        matched_chars = sum(len(n) * cnt for n, cnt in hit_counts.items())
        score = (len(matched_cols), matched_chars, -row_idx)
        if score > best_score:
            best_score = score
            best_row = row

            ordered_needles = sorted(hit_counts.keys(), key=lambda n: first_order[n])
            best_rules = [
                TextReplaceRule(
                    find_text=needle,
                    column=cand_by_text[needle][0],
                    fmt=cand_by_text[needle][1],
                    prefix="",
                    suffix="",
                    enabled=True,
                    source="sample",
                    match_count=hit_counts[needle],
                    locations=hit_locs[needle],
                )
                for needle in ordered_needles
            ]

    if best_row is None:
        return None, []
    return best_row.row_number, best_rules


def count_text_rule_matches(
    docx_path: str,
    rules: Sequence[TextReplaceRule],
) -> List[TextReplaceRule]:
    paragraphs = _extract_paragraph_texts(docx_path)
    active_needles = sorted(
        {r.find_text for r in rules if r.find_text},
        key=len,
        reverse=True,
    )

    counts: Dict[str, int] = {n: 0 for n in active_needles}
    locs: Dict[str, List[str]] = {n: [] for n in active_needles}

    for _part, loc, text in paragraphs:
        for needle in active_needles:
            c = text.count(needle)
            if c > 0:
                counts[needle] += c
                if loc not in locs[needle]:
                    locs[needle].append(loc)

    for rule in rules:
        if rule.find_text:
            rule.match_count = counts.get(rule.find_text, 0)
            rule.locations = list(locs.get(rule.find_text, []))
        else:
            rule.match_count = 0
            rule.locations = []

    return list(rules)


def auto_detect_template(
    docx_path: str,
    dataset: ExcelDataset,
    mode: str = "auto",
    sample_row_number: Optional[int] = None,
    highlight_colors: Iterable[str] = DEFAULT_HIGHLIGHT_COLORS,
) -> AutoDetectResult:
    if mode not in DETECTION_MODES:
        raise ValueError(f"不支持的识别模式：{mode}")

    if mode == "manual":
        return AutoDetectResult(
            resolved_mode="manual",
            summary_message="已切换为纯手动指定模式，请在下方添加「原模板文字 → Excel 列」替换规则。",
        )

    if mode in ("auto", "highlight"):
        slots = scan_docx_highlights(docx_path, highlight_colors=highlight_colors)
        if slots or mode == "highlight":
            mappings = auto_map_fields(slots, dataset) if slots else []
            mapped_cnt = sum(1 for m in mappings if m.enabled and m.column)
            if slots:
                msg = f"黄色高亮模式：识别到 {len(slots)} 处，已自动匹配 {mapped_cnt} 处"
            else:
                msg = "未扫描到黄色高亮；可切到样本反推或添加手动规则"
            return AutoDetectResult(
                resolved_mode="highlight",
                slots=slots,
                mappings=mappings,
                summary_message=msg,
            )

    if mode in ("auto", "placeholder"):
        ph_rules = scan_docx_placeholders(docx_path, dataset)
        if ph_rules or mode == "placeholder":
            mapped_cnt = sum(1 for r in ph_rules if r.enabled and r.column)
            if ph_rules:
                msg = f"占位符模式：识别到 {len(ph_rules)} 个，已自动匹配 {mapped_cnt} 个"
            else:
                msg = "未扫描到 {{占位符}}；可切到样本反推或添加手动规则"
            return AutoDetectResult(
                resolved_mode="placeholder",
                text_rules=ph_rules,
                summary_message=msg,
            )

    row_no, sample_rules = detect_sample_row_and_rules(
        docx_path, dataset, sample_row_number=sample_row_number
    )
    if sample_rules:
        total_hits = sum(r.match_count for r in sample_rules)
        msg = f"样本反推：基准第 {row_no} 行，识别 {len(sample_rules)} 项（共命中 {total_hits} 处）"
    else:
        msg = "未自动匹配到模板文字，请点击「+ 新增手动替换规则」"
    return AutoDetectResult(
        resolved_mode="sample",
        text_rules=sample_rules,
        sample_row_number=row_no,
        summary_message=msg,
    )


def suggest_filename_pattern(
    dataset: ExcelDataset,
    mappings: Sequence[FieldMapping] = (),
    text_rules: Sequence[TextReplaceRule] = (),
) -> str:
    headers = dataset.headers
    idx_col = next((h for h in headers if "索引" in h or "编号" in h), None)
    name_col = next(
        (h for h in headers if any(k in h for k in ("单位", "公司", "名称", "客户"))),
        None,
    )
    if idx_col and name_col and idx_col != name_col:
        return f"{{{idx_col}}}_{{{name_col}}}"
    if idx_col:
        return f"{{{idx_col}}}"
    if name_col:
        return f"{{{name_col}}}"

    mapped_cols: List[str] = []
    for m in mappings:
        if m.enabled and m.column and m.column not in mapped_cols:
            mapped_cols.append(m.column)
        if len(mapped_cols) == 2:
            break
    if len(mapped_cols) < 2:
        for r in text_rules:
            if r.enabled and r.column and r.column not in mapped_cols:
                mapped_cols.append(r.column)
            if len(mapped_cols) == 2:
                break
    if mapped_cols:
        return "_".join(f"{{{c}}}" for c in mapped_cols)
    if headers:
        return f"{{{headers[0]}}}"
    return "文档_{行号}"


def sanitize_path_component(name: str, max_len: int = 120) -> str:
    cleaned = _INVALID_FILENAME_CHARS_RE.sub("_", str(name or ""))
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len].rstrip(" .")
    return cleaned


def render_filename(
    pattern: str,
    row: ExcelRow,
    fallback_stem: Optional[str] = None,
) -> str:
    effective_pattern = (pattern or "").strip()

    def repl(match: re.Match[str]) -> str:
        key = match.group(1).strip()
        if key in ("行号", "row", "ROW"):
            return str(row.row_number)
        if key in row.display_values:
            return row.display_values[key]
        return ""

    rendered = _PLACEHOLDER_RE.sub(repl, effective_pattern) if effective_pattern else ""
    if rendered.lower().endswith(".docx"):
        rendered = rendered[:-5]
    stem = sanitize_path_component(rendered)
    if not stem or stem.strip("_") == "":
        stem = sanitize_path_component(fallback_stem or f"文档_第{row.row_number}行")
    return f"{stem}.docx"


# ----------------------------------------------------------------------
# XML 精准替换与一对多多行表格克隆
# ----------------------------------------------------------------------
def _set_run_text_preserve_space(t_el: ET._Element, text: str) -> None:
    t_el.text = text
    if text and (text[0].isspace() or text[-1].isspace()):
        t_el.set(f"{{{XML_NS}}}space", "preserve")
    elif f"{{{XML_NS}}}space" in t_el.attrib:
        del t_el.attrib[f"{{{XML_NS}}}space"]


def _replace_highlight_runs(runs: Sequence[ET._Element], new_text: str) -> None:
    first_run = runs[0]
    first_t_list = first_run.findall(f"{{{W_NS}}}t")
    if first_t_list:
        _set_run_text_preserve_space(first_t_list[0], new_text)
        for extra_t in first_t_list[1:]:
            extra_t.text = ""
    else:
        t_new = ET.SubElement(first_run, f"{{{W_NS}}}t")
        _set_run_text_preserve_space(t_new, new_text)

    for secondary_run in runs[1:]:
        for t_el in secondary_run.findall(f"{{{W_NS}}}t"):
            t_el.text = ""


def _remove_highlights_in_tree(
    root: ET._Element,
    highlight_colors: Iterable[str] = DEFAULT_HIGHLIGHT_COLORS,
) -> int:
    color_set = {c.strip().lower() for c in highlight_colors if c.strip()}
    removed = 0
    for hl in root.xpath(".//w:highlight", namespaces=NS):
        val = (hl.get(f"{{{W_NS}}}val") or "").strip().lower()
        if not color_set or val in color_set:
            parent = hl.getparent()
            if parent is not None:
                parent.remove(hl)
                removed += 1
    return removed


def _apply_text_rules_to_paragraph(
    p_el: ET._Element,
    needle_to_replacement: Dict[str, str],
    needles_desc: Sequence[str],
) -> int:
    t_nodes = _collect_direct_paragraph_text_nodes(p_el)
    if not t_nodes:
        return 0

    spans: List[Tuple[int, int, ET._Element]] = []
    parts: List[str] = []
    cursor = 0
    for t_el in t_nodes:
        txt = t_el.text or ""
        parts.append(txt)
        spans.append((cursor, cursor + len(txt), t_el))
        cursor += len(txt)

    full_text = "".join(parts)
    if not full_text:
        return 0

    hits = _find_non_overlapping_hits(full_text, needles_desc)
    if not hits:
        return 0

    for start, end, needle in reversed(hits):
        replacement = needle_to_replacement[needle]
        overlapping = [
            (s_start, s_end, t_el)
            for s_start, s_end, t_el in spans
            if s_end > start and s_start < end
        ]
        if not overlapping:
            continue

        first_start, _first_end, first_t = overlapping[0]
        first_txt = first_t.text or ""
        head_keep = first_txt[: start - first_start]

        if len(overlapping) == 1:
            tail_keep = first_txt[end - first_start :]
            _set_run_text_preserve_space(first_t, head_keep + replacement + tail_keep)
        else:
            _set_run_text_preserve_space(first_t, head_keep + replacement)
            for _m_s, _m_e, mid_t in overlapping[1:-1]:
                mid_t.text = ""
            last_start, _last_end, last_t = overlapping[-1]
            last_txt = last_t.text or ""
            tail_keep = last_txt[end - last_start :]
            _set_run_text_preserve_space(last_t, tail_keep)

    return len(hits)


def format_replacement(rule, raw_val: Any) -> str:
    """Blank zero money including the rule's currency prefix/suffix, only in the document."""
    if re.fullmatch(r"[¥￥]?[+-]?(?:0+|0{1,3}(?:,000)+)(?:\.0+)?", str(raw_val).strip()):
        title = rule.column.strip().rstrip("：:")
        if not re.search(r"数量|编号|编码|代码|账号|比例|率|%|日期|名称|面积|年限|月数|天数", title):
            if rule.fmt in ("number_2", "rmb_upper") or re.search(
                r"(?:金额|余额|发生额|原值|净值|价款|税额|残值|借方|贷方|账面价值|累计折旧)(?:[（(]元[）)])?$", title
            ):
                return ""
    return f"{rule.prefix}{format_value(raw_val, rule.fmt)}{rule.suffix}"


def _build_needle_map(
    row: ExcelRow, text_rules: Sequence[TextReplaceRule]
) -> Tuple[Dict[str, str], List[str]]:
    active = [r for r in text_rules if r.enabled and r.find_text and r.column]
    if not active:
        return {}, []
    needle_to_replacement: Dict[str, str] = {}
    for rule in active:
        raw_val = row.values.get(rule.column)
        needle_to_replacement[rule.find_text] = format_replacement(rule, raw_val)
    needles_desc = sorted(needle_to_replacement.keys(), key=len, reverse=True)
    return needle_to_replacement, needles_desc


def _apply_text_rules_to_paragraphs(
    paragraphs: Sequence[ET._Element],
    row: ExcelRow,
    text_rules: Sequence[TextReplaceRule],
) -> int:
    needle_map, needles_desc = _build_needle_map(row, text_rules)
    if not needles_desc:
        return 0
    total_hits = 0
    for p in paragraphs:
        total_hits += _apply_text_rules_to_paragraph(p, needle_map, needles_desc)
    return total_hits


def _apply_text_rules_to_tree(
    root: ET._Element,
    row: ExcelRow,
    text_rules: Sequence[TextReplaceRule],
) -> int:
    return _apply_text_rules_to_paragraphs(root.xpath(".//w:p", namespaces=NS), row, text_rules)


def _find_ancestor_tr(el: ET._Element) -> Optional[ET._Element]:
    tr_tag = f"{{{W_NS}}}tr"
    cur = el.getparent()
    while cur is not None:
        if cur.tag == tr_tag:
            return cur
        cur = cur.getparent()
    return None


def _identify_repeatable_detail_trs(
    root: ET._Element,
    highlight_tr_set: Set[ET._Element],
    active_text_rules: Sequence[TextReplaceRule],
) -> List[ET._Element]:
    """识别可克隆扩充的多列明细表格数据行（排除单列布局外框表与表头第0行）。"""
    tr_tag = f"{{{W_NS}}}tr"
    tc_tag = f"{{{W_NS}}}tc"
    needles = [r.find_text for r in active_text_rules if r.enabled and r.find_text and r.column]
    repeatable: List[ET._Element] = []

    for tbl in root.xpath(".//w:tbl", namespaces=NS):
        tr_list = [child for child in tbl if child.tag == tr_tag]
        if len(tr_list) < 2:
            continue
        for tr in tr_list[1:]:
            tc_list = [child for child in tr if child.tag == tc_tag]
            if len(tc_list) < 2:
                continue
            has_field = tr in highlight_tr_set
            if not has_field and needles:
                tr_text = "".join(
                    t.text or ""
                    for p in tr.xpath(".//w:p", namespaces=NS)
                    for t in _collect_direct_paragraph_text_nodes(p)
                )
                has_field = any(n in tr_text for n in needles)
            if has_field:
                repeatable.append(tr)

    return repeatable


def read_template_bytes_map(template_path: str) -> Dict[str, bytes]:
    path = Path(template_path)
    if not path.is_file():
        raise FileNotFoundError(f"找不到 Word 模板文件：{template_path}")
    data_map: Dict[str, bytes] = {}
    with zipfile.ZipFile(path, "r") as zin:
        for item in zin.infolist():
            data_map[item.filename] = zin.read(item.filename)
    return data_map


def generate_single_docx(
    template_bytes_map: Dict[str, bytes],
    out_path: str,
    row: ExcelRow,
    mappings: Sequence[FieldMapping] = (),
    remove_highlights: bool = True,
    highlight_colors: Iterable[str] = DEFAULT_HIGHLIGHT_COLORS,
    text_rules: Sequence[TextReplaceRule] = (),
    rows: Optional[Sequence[ExcelRow]] = None,
) -> Tuple[int, int]:
    """基于模板字节缓存与单行（或一对多多行分组）数据生成一份独立的 .docx 文件。

    - 当 rows 为空或仅 1 行时，走单行精准替换（与 v2 逐字节一致）；
    - 当 rows 包含多行（一对多合并）时，自动识别多列明细表格数据行并克隆为 k 行，
      每行分别填入对应明细记录，其余表头/正文/落款字段使用首行记录。
    """
    effective_rows: List[ExcelRow] = list(rows) if rows else [row]
    primary_row = effective_rows[0]
    multi_row_mode = len(effective_rows) > 1

    mapping_by_id: Dict[int, FieldMapping] = {m.slot_id: m for m in mappings}
    has_active_mappings = any(m.enabled and m.column for m in mappings)
    active_text_rules = [r for r in text_rules if r.enabled and r.find_text and r.column]
    has_active_text_rules = bool(active_text_rules)

    target_parts = _list_target_xml_parts(list(template_bytes_map.keys()))

    updated_xml_map: Dict[str, bytes] = {}
    slot_id = 0
    replaced_slots = 0
    replaced_text_hits = 0
    removed_highlights = 0

    for part_name in target_parts:
        raw_bytes = template_bytes_map[part_name]
        root = ET.fromstring(raw_bytes)
        part_changed = False

        if not multi_row_mode:
            if has_active_mappings or mapping_by_id:
                groups = _extract_highlight_run_groups(root, part_name, highlight_colors)
                for _loc, runs, _merged_text in groups:
                    mapping = mapping_by_id.get(slot_id)
                    if mapping and mapping.enabled and mapping.column:
                        raw_val = primary_row.values.get(mapping.column)
                        new_text = format_replacement(mapping, raw_val)
                        _replace_highlight_runs(runs, new_text)
                        replaced_slots += 1
                        part_changed = True
                    slot_id += 1

            if has_active_text_rules:
                hits = _apply_text_rules_to_tree(root, primary_row, active_text_rules)
                if hits > 0:
                    replaced_text_hits += hits
                    part_changed = True
        else:
            # 一对多多行模式：先绑定当前 part 内的所有高亮槽位并定位所属 <w:tr>
            raw_hl_groups: List[Tuple[ET._Element, List[ET._Element], str]] = []
            slot_entries: List[Tuple[int, ET._Element, List[ET._Element], Optional[FieldMapping]]] = []
            highlight_trs: Set[ET._Element] = set()
            tr_slot_mappings: Dict[ET._Element, List[Optional[FieldMapping]]] = {}

            if has_active_mappings or mapping_by_id:
                raw_hl_groups = _extract_highlight_run_groups_in_element(root, highlight_colors)
                for p_el, runs, _merged in raw_hl_groups:
                    m = mapping_by_id.get(slot_id)
                    slot_entries.append((slot_id, p_el, runs, m))
                    anc_tr = _find_ancestor_tr(p_el)
                    if anc_tr is not None:
                        tr_slot_mappings.setdefault(anc_tr, []).append(m)
                        if m and m.enabled and m.column:
                            highlight_trs.add(anc_tr)
                    slot_id += 1

            repeatable_trs = _identify_repeatable_detail_trs(
                root, highlight_trs, active_text_rules
            )
            repeatable_tr_set = set(repeatable_trs)

            # 1) 替换非明细行区域的高亮槽位（使用主行 primary_row）
            for _sid, p_el, runs, m in slot_entries:
                anc_tr = _find_ancestor_tr(p_el)
                if anc_tr in repeatable_tr_set:
                    continue
                if m and m.enabled and m.column:
                    raw_val = primary_row.values.get(m.column)
                    _replace_highlight_runs(runs, format_replacement(m, raw_val))
                    replaced_slots += 1
                    part_changed = True

            # 2) 克隆每个可重复明细行 <w:tr>，逐行替换
            cloned_tr_all: Set[ET._Element] = set()
            for tmpl_tr in repeatable_trs:
                parent_tbl = tmpl_tr.getparent()
                if parent_tbl is None:
                    continue
                insert_pos = list(parent_tbl).index(tmpl_tr)
                row_mappings = tr_slot_mappings.get(tmpl_tr, [])

                tr_instances: List[ET._Element] = [tmpl_tr]
                for idx_copy in range(1, len(effective_rows)):
                    cloned = copy.deepcopy(tmpl_tr)
                    parent_tbl.insert(insert_pos + idx_copy, cloned)
                    tr_instances.append(cloned)
                part_changed = True

                for tr_el, row_item in zip(tr_instances, effective_rows):
                    cloned_tr_all.add(tr_el)
                    if row_mappings:
                        tr_hl_groups = _extract_highlight_run_groups_in_element(
                            tr_el, highlight_colors
                        )
                        for (_p, runs, _txt), m in zip(tr_hl_groups, row_mappings):
                            if m and m.enabled and m.column:
                                raw_val = row_item.values.get(m.column)
                                _replace_highlight_runs(runs, format_replacement(m, raw_val))
                                replaced_slots += 1
                    if has_active_text_rules:
                        hits = _apply_text_rules_to_paragraphs(
                            tr_el.xpath(".//w:p", namespaces=NS),
                            row_item,
                            active_text_rules,
                        )
                        replaced_text_hits += hits

            # 3) 替换非明细行区域的文本/手动规则（使用主行 primary_row）
            if has_active_text_rules:
                non_detail_ps = [
                    p
                    for p in root.xpath(".//w:p", namespaces=NS)
                    if _find_ancestor_tr(p) not in cloned_tr_all
                ]
                hits = _apply_text_rules_to_paragraphs(
                    non_detail_ps, primary_row, active_text_rules
                )
                if hits > 0:
                    replaced_text_hits += hits
                    part_changed = True

        if remove_highlights:
            rem = _remove_highlights_in_tree(root, highlight_colors)
            if rem > 0:
                removed_highlights += rem
                part_changed = True

        if part_changed:
            updated_xml_map[part_name] = ET.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

    out_file = Path(out_path)
    out_file.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_file, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in template_bytes_map.items():
            if name in updated_xml_map:
                zout.writestr(name, updated_xml_map[name])
            else:
                zout.writestr(name, data)

    return replaced_slots + replaced_text_hits, removed_highlights


# ----------------------------------------------------------------------
# 纯 XML 合并打印总档、批量转 PDF、导出审计发函控制清单 Excel
# ----------------------------------------------------------------------
def merge_docx_files(docx_paths: Sequence[str], output_path: str) -> str:
    """将基于同一模板生成的多份 .docx 纯 XML 离线合并为一份带分页符的打印总档。"""
    valid_paths = [Path(p) for p in docx_paths if p and Path(p).is_file()]
    if not valid_paths:
        raise ValueError("没有可供合并的有效 .docx 文件")

    base_path = valid_paths[0]
    out_file = Path(output_path)
    out_file.parent.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(base_path, "r") as zbase:
        base_map = {item.filename: zbase.read(item.filename) for item in zbase.infolist()}

    base_root = ET.fromstring(base_map["word/document.xml"])
    base_body = base_root.find(f"{{{W_NS}}}body")
    if base_body is None:
        raise ValueError("基础 Word 文档缺少 w:body 节点")

    sect_pr_tag = f"{{{W_NS}}}sectPr"
    saved_sect_pr = None
    for child in list(base_body):
        if child.tag == sect_pr_tag:
            saved_sect_pr = child
            base_body.remove(child)

    for next_path in valid_paths[1:]:
        # 插入硬分页符，确保每份函证独立起新页
        pb_p = ET.Element(f"{{{W_NS}}}p")
        pb_r = ET.SubElement(pb_p, f"{{{W_NS}}}r")
        pb_br = ET.SubElement(pb_r, f"{{{W_NS}}}br")
        pb_br.set(f"{{{W_NS}}}type", "page")
        base_body.append(pb_p)

        with zipfile.ZipFile(next_path, "r") as znext:
            next_root = ET.fromstring(znext.read("word/document.xml"))
        next_body = next_root.find(f"{{{W_NS}}}body")
        if next_body is None:
            continue
        for child in next_body:
            if child.tag == sect_pr_tag:
                continue
            base_body.append(copy.deepcopy(child))

    if saved_sect_pr is not None:
        base_body.append(saved_sect_pr)

    base_map["word/document.xml"] = ET.tostring(
        base_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    with zipfile.ZipFile(out_file, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in base_map.items():
            zout.writestr(name, data)

    return str(out_file)


def export_docx_to_pdf(
    docx_paths: Sequence[str],
    pdf_output_dir: Optional[str] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> PdfExportSummary:
    """调用 Windows 本机 Microsoft Word 或 WPS Office COM 批量将 .docx 转为 .pdf。"""
    valid_paths = [Path(p).resolve() for p in docx_paths if p and Path(p).is_file()]
    summary = PdfExportSummary(total=len(valid_paths))
    if not valid_paths:
        return summary

    if pdf_output_dir:
        pdf_root = Path(pdf_output_dir).resolve()
        pdf_root.mkdir(parents=True, exist_ok=True)
        summary.pdf_dir = str(pdf_root)
    else:
        pdf_root = None

    if sys.platform != "win32":
        summary.failed = len(valid_paths)
        summary.errors.append("仅 Windows 系统支持调用本机 Word/WPS 自动转 PDF。")
        return summary

    try:
        import pythoncom  # type: ignore[import-not-found]
        import win32com.client  # type: ignore[import-not-found]
    except Exception:
        summary.failed = len(valid_paths)
        summary.errors.append("当前运行环境未包含 pywin32 COM 组件，无法自动转 PDF。")
        return summary

    pythoncom.CoInitialize()
    word_app = None
    try:
        for prog_id, label in (
            ("Word.Application", "Microsoft Word"),
            ("Kwps.Application", "WPS Office"),
            ("KWPS.Application", "WPS Office"),
            ("wps.Application", "WPS Office"),
        ):
            try:
                word_app = win32com.client.DispatchEx(prog_id)
                summary.engine_name = label
                break
            except Exception:
                word_app = None

        if word_app is None:
            summary.failed = len(valid_paths)
            summary.errors.append(
                "未检测到可用的 Microsoft Word 或 WPS Office，已跳过 PDF 导出（Word 文件已正常生成）。"
            )
            return summary

        try:
            word_app.Visible = False
        except Exception:
            pass
        try:
            word_app.DisplayAlerts = 0
        except Exception:
            pass

        for idx, src in enumerate(valid_paths, start=1):
            dst = (pdf_root / f"{src.stem}.pdf") if pdf_root else src.with_suffix(".pdf")
            dst.parent.mkdir(parents=True, exist_ok=True)
            doc = None
            try:
                doc = word_app.Documents.Open(str(src), ReadOnly=True)
                try:
                    doc.SaveAs2(str(dst), FileFormat=17)
                except Exception:
                    doc.SaveAs(str(dst), FileFormat=17)
                summary.pdf_paths[str(src)] = str(dst)
                summary.succeeded += 1
            except Exception as exc:  # noqa: BLE001
                summary.failed += 1
                summary.errors.append(f"{src.name} 转 PDF 失败：{exc}")
            finally:
                if doc is not None:
                    try:
                        doc.Close(False)
                    except Exception:
                        pass
            if progress_callback is not None:
                progress_callback(idx, len(valid_paths), str(dst))
    finally:
        if word_app is not None:
            try:
                word_app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return summary


def _estimate_excel_col_width(text: str) -> int:
    width = 0
    for ch in str(text or ""):
        width += 2 if ord(ch) > 127 else 1
    return width


def export_control_ledger(
    summary: GenerationSummary,
    dataset: ExcelDataset,
    config: GenerationConfig,
    ledger_path: Optional[str] = None,
) -> str:
    """导出审计底稿级《发函控制清单.xlsx》，汇总每份生成结果与关键业务字段。"""
    out_root = Path(config.output_dir)
    out_root.mkdir(parents=True, exist_ok=True)
    target_path = Path(ledger_path) if ledger_path else (out_root / config.ledger_filename)
    target_path.parent.mkdir(parents=True, exist_ok=True)

    # 收集重点展示列（优先按映射列、分组列顺序展示，不足时补齐清单主要列）
    key_cols: List[str] = []
    for col in config.merge_group_columns:
        if col in dataset.headers and col not in key_cols:
            key_cols.append(col)
    for m in config.mappings:
        if m.enabled and m.column and m.column in dataset.headers and m.column not in key_cols:
            key_cols.append(m.column)
    for r in config.text_rules:
        if r.enabled and r.column and r.column in dataset.headers and r.column not in key_cols:
            key_cols.append(r.column)
    if not key_cols:
        key_cols = list(dataset.headers[:8])

    row_by_num: Dict[int, ExcelRow] = {r.row_number: r for r in dataset.rows}
    include_pdf_col = bool(config.export_pdf or any(it.pdf_path for it in summary.items))

    headers = ["序号", "生成状态", "输出文件名", "合并明细行数", "Excel行号"] + key_cols
    if include_pdf_col:
        headers.append("PDF文件")
    headers.extend(["生成时间", "发函/回函追踪备注"])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "发函控制清单"

    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    header_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=10, color="1F2937")
    ok_font = Font(name="微软雅黑", size=10, bold=True, color="15803D")
    err_font = Font(name="微软雅黑", size=10, bold=True, color="DC2626")
    stripe_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    thin_side = Side(style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(1, col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 24

    now_str = _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    col_widths: List[int] = [_estimate_excel_col_width(h) + 4 for h in headers]

    for seq_idx, item in enumerate(summary.items, start=1):
        row_nums = item.row_numbers if item.row_numbers else [item.row_number]
        src_rows = [row_by_num[n] for n in row_nums if n in row_by_num]

        rel_out = ""
        if item.output_path:
            try:
                rel_out = str(Path(item.output_path).relative_to(out_root))
            except ValueError:
                rel_out = Path(item.output_path).name

        row_cells: List[Any] = [
            seq_idx,
            "成功" if item.status == "ok" else f"失败：{item.message}",
            rel_out,
            item.merged_count,
            ", ".join(str(n) for n in row_nums),
        ]

        for col_name in key_cols:
            vals = [r.display_values.get(col_name, "") for r in src_rows]
            # 去重保序展示（如同一公司名不重复拼接；不同账号/金额用 " / " 分隔）
            uniq_vals: List[str] = []
            for v in vals:
                if v and v not in uniq_vals:
                    uniq_vals.append(v)
            row_cells.append(" / ".join(uniq_vals))

        if include_pdf_col:
            pdf_rel = ""
            if item.pdf_path:
                try:
                    pdf_rel = str(Path(item.pdf_path).relative_to(out_root))
                except ValueError:
                    pdf_rel = Path(item.pdf_path).name
            row_cells.append(pdf_rel)

        row_cells.extend([now_str, ""])
        ws.append(row_cells)

        r_idx = seq_idx + 1
        ws.row_dimensions[r_idx].height = 20
        for c_idx, val in enumerate(row_cells, start=1):
            cell = ws.cell(r_idx, c_idx)
            cell.border = border
            if c_idx == 2:
                cell.font = ok_font if item.status == "ok" else err_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (1, 4, 5):
                cell.font = body_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = body_font
                cell.alignment = Alignment(horizontal="left", vertical="center")
            if seq_idx % 2 == 0:
                cell.fill = stripe_fill
            col_widths[c_idx - 1] = max(
                col_widths[c_idx - 1], min(_estimate_excel_col_width(str(val)) + 4, 48)
            )

    for c_idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(c_idx)].width = max(width, 10)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(summary.items) + 1}"
    wb.save(target_path)
    wb.close()
    return str(target_path)


def _group_rows_for_merging(
    rows: Sequence[ExcelRow],
    merge_group_columns: Sequence[str],
) -> List[List[ExcelRow]]:
    """按 merge_group_columns 将明细行分组（保序）；未配置时每行独立成组。"""
    active_cols = [c.strip() for c in merge_group_columns if c and c.strip()]
    if not active_cols:
        return [[r] for r in rows]

    groups_by_key: Dict[Tuple[str, ...], List[ExcelRow]] = {}
    ordered_keys: List[Tuple[str, ...]] = []
    for row in rows:
        key = tuple(row.display_values.get(c, "").strip() for c in active_cols)
        # 若分组键全为空，避免错误把无归属行混并在一起，按行号独立成组
        if not any(key):
            key = (f"__row_{row.row_number}",)
        if key not in groups_by_key:
            groups_by_key[key] = []
            ordered_keys.append(key)
        groups_by_key[key].append(row)

    return [groups_by_key[k] for k in ordered_keys]


def batch_generate(
    config: GenerationConfig,
    progress_callback: Optional[Callable[[int, int, GenerationItemResult], None]] = None,
) -> GenerationSummary:
    """执行批量生成任务（含一对多合并、合并打印总档、批量转 PDF 与控制清单导出）。"""
    template_bytes_map = read_template_bytes_map(config.template_path)
    dataset = load_excel_data(
        config.excel_path,
        sheet_name=config.sheet_name,
        header_row=config.header_row,
    )

    target_rows: List[ExcelRow] = []
    for row in dataset.rows:
        if config.skip_hidden_rows and row.hidden:
            continue
        if (
            config.selected_row_numbers is not None
            and row.row_number not in config.selected_row_numbers
        ):
            continue
        target_rows.append(row)

    row_groups = _group_rows_for_merging(target_rows, config.merge_group_columns)

    out_root = Path(config.output_dir)
    out_root.mkdir(parents=True, exist_ok=True)

    used_paths_lower: Set[str] = set()
    items: List[GenerationItemResult] = []
    succeeded = 0
    failed = 0
    total = len(row_groups)
    generated_docx_paths: List[str] = []

    for idx, group in enumerate(row_groups, start=1):
        primary_row = group[0]
        row_nums = [r.row_number for r in group]
        try:
            folder = out_root
            if config.group_by_column:
                grp_val = primary_row.display_values.get(config.group_by_column, "")
                grp_name = sanitize_path_component(grp_val) or "未分组"
                folder = out_root / grp_name

            filename = render_filename(config.filename_pattern, primary_row)
            candidate = folder / filename

            stem = candidate.stem
            suffix = candidate.suffix
            seq = 2
            while (
                str(candidate).lower() in used_paths_lower
                or (not config.overwrite and candidate.exists())
            ):
                candidate = folder / f"{stem}_{seq}{suffix}"
                seq += 1

            used_paths_lower.add(str(candidate).lower())

            replaced_total, removed = generate_single_docx(
                template_bytes_map=template_bytes_map,
                out_path=str(candidate),
                row=primary_row,
                mappings=config.mappings,
                remove_highlights=config.remove_highlights,
                highlight_colors=config.highlight_colors,
                text_rules=config.text_rules,
                rows=group,
            )
            item = GenerationItemResult(
                row_number=primary_row.row_number,
                output_path=str(candidate),
                status="ok",
                message="生成成功" if len(group) == 1 else f"生成成功（合并 {len(group)} 条明细）",
                replaced_slots=replaced_total,
                replaced_text_hits=replaced_total if not config.mappings else 0,
                removed_highlights=removed,
                row_numbers=row_nums,
                merged_count=len(group),
            )
            generated_docx_paths.append(str(candidate))
            succeeded += 1
        except Exception as exc:  # noqa: BLE001
            item = GenerationItemResult(
                row_number=primary_row.row_number,
                output_path="",
                status="error",
                message=str(exc),
                row_numbers=row_nums,
                merged_count=len(group),
            )
            failed += 1

        items.append(item)
        if progress_callback is not None:
            progress_callback(idx, total, item)

    summary = GenerationSummary(
        total=total,
        succeeded=succeeded,
        failed=failed,
        output_dir=str(out_root),
        items=items,
    )

    # 后处理 1：纯 XML 离线合并打印总档
    if config.export_merged_print_docx and generated_docx_paths:
        merged_name = sanitize_path_component(config.merged_print_filename) or "全部合并打印版.docx"
        if not merged_name.lower().endswith(".docx"):
            merged_name += ".docx"
        summary.merged_print_path = merge_docx_files(
            generated_docx_paths, str(out_root / merged_name)
        )

    # 后处理 2：批量导出 PDF（调用本机 Word/WPS COM，容错不中断）
    if config.export_pdf and generated_docx_paths:
        pdf_res = export_docx_to_pdf(
            generated_docx_paths,
            pdf_output_dir=str(out_root / "PDF导出"),
        )
        summary.pdf_dir = pdf_res.pdf_dir
        summary.pdf_succeeded = pdf_res.succeeded
        summary.pdf_failed = pdf_res.failed
        summary.pdf_engine = pdf_res.engine_name
        if pdf_res.errors:
            summary.pdf_error = "；".join(pdf_res.errors[:3])
        for it in summary.items:
            if it.output_path:
                resolved_key = str(Path(it.output_path).resolve())
                if resolved_key in pdf_res.pdf_paths:
                    it.pdf_path = pdf_res.pdf_paths[resolved_key]

    # 后处理 3：导出审计发函控制清单 Excel
    if config.export_ledger:
        ledger_name = sanitize_path_component(config.ledger_filename) or "发函控制清单.xlsx"
        if not ledger_name.lower().endswith(".xlsx"):
            ledger_name += ".xlsx"
        summary.ledger_path = export_control_ledger(
            summary, dataset, config, ledger_path=str(out_root / ledger_name)
        )

    return summary


# ----------------------------------------------------------------------
# JSON 配置方案持久化（兼容 v1 / v2 / v3）
# ----------------------------------------------------------------------
def save_profile(
    profile_path: str,
    mappings: Sequence[FieldMapping],
    options: Optional[Dict[str, Any]] = None,
    text_rules: Sequence[TextReplaceRule] = (),
) -> None:
    payload = {
        "version": 2,
        "options": options or {},
        "mappings": [m.to_dict() for m in mappings],
        "text_rules": [r.to_dict() for r in text_rules],
    }
    p = Path(profile_path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def load_profile(profile_path: str) -> Dict[str, Any]:
    p = Path(profile_path)
    if not p.is_file():
        raise FileNotFoundError(f"找不到配置文件：{profile_path}")
    raw = json.loads(p.read_text(encoding="utf-8"))
    mappings = [FieldMapping.from_dict(m) for m in raw.get("mappings", [])]
    text_rules = [TextReplaceRule.from_dict(r) for r in raw.get("text_rules", [])]
    return {
        "version": raw.get("version", 1),
        "options": raw.get("options", {}),
        "mappings": mappings,
        "text_rules": text_rules,
    }


def apply_profile_to_slots(
    slots: Sequence[HighlightSlot],
    profile_mappings: Sequence[FieldMapping],
    available_headers: Sequence[str],
) -> List[FieldMapping]:
    header_set = set(available_headers)
    by_slot_id = {m.slot_id: m for m in profile_mappings}
    by_orig_text: Dict[str, List[FieldMapping]] = {}
    for m in profile_mappings:
        by_orig_text.setdefault(m.original_text, []).append(m)

    result: List[FieldMapping] = []
    used_text_idx: Dict[str, int] = {}

    for slot in slots:
        matched: Optional[FieldMapping] = None
        cand = by_slot_id.get(slot.slot_id)
        if cand is not None and (
            cand.original_text == slot.original_text
            or len(profile_mappings) == len(slots)
        ):
            matched = cand
        elif slot.original_text in by_orig_text:
            cands = by_orig_text[slot.original_text]
            idx = used_text_idx.get(slot.original_text, 0)
            matched = cands[min(idx, len(cands) - 1)]
            used_text_idx[slot.original_text] = idx + 1

        if matched is not None:
            col = matched.column if (not header_set or matched.column in header_set) else ""
            result.append(
                FieldMapping(
                    slot_id=slot.slot_id,
                    part_name=slot.part_name,
                    location=slot.location,
                    original_text=slot.original_text,
                    prefix=matched.prefix,
                    suffix=matched.suffix,
                    column=col,
                    fmt=matched.fmt if matched.fmt in FORMAT_OPTIONS else "text",
                    enabled=matched.enabled and bool(col),
                )
            )
        else:
            result.append(
                FieldMapping(
                    slot_id=slot.slot_id,
                    part_name=slot.part_name,
                    location=slot.location,
                    original_text=slot.original_text,
                    prefix=slot.prefix,
                    suffix="",
                    column="",
                    fmt=_infer_format_from_sample(slot.sample_value),
                    enabled=False,
                )
            )

    return result


def apply_profile_to_text_rules(
    profile_rules: Sequence[TextReplaceRule],
    available_headers: Sequence[str],
    docx_path: Optional[str] = None,
) -> List[TextReplaceRule]:
    header_set = set(available_headers)
    applied: List[TextReplaceRule] = []
    for r in profile_rules:
        if not r.find_text:
            continue
        col = r.column if (not header_set or r.column in header_set) else ""
        applied.append(
            TextReplaceRule(
                find_text=r.find_text,
                column=col,
                fmt=r.fmt if r.fmt in FORMAT_OPTIONS else "text",
                prefix=r.prefix,
                suffix=r.suffix,
                enabled=r.enabled and bool(col),
                source=r.source,
            )
        )
    if docx_path:
        count_text_rule_matches(docx_path, applied)
    return applied
