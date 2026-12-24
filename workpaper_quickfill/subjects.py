"""Version-bound subject plans for the 2024 template library."""

import hashlib
import json
import re
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal
from copy import deepcopy
from functools import lru_cache
from pathlib import Path

from .blank_diagnostics import lookup_blank_errors
from .errors import _fail


@lru_cache(maxsize=1)
def catalog():
    return json.loads(Path(__file__).with_name("subject_layouts.json").read_text("utf8"))


def require(condition, message):
    if not condition:
        _fail("subject_invalid", message)


ACCEPTANCE_FILE = "subject_acceptance.json"
REPAIRED_ALIASES_FILE = "repaired_quote_aliases.json"
REPAIRED_TEMPLATE_ALIASES_FILE = "repaired_template_aliases.json"
ACCEPTANCE_STATUSES = ("full-passed", "blocked", "sample-written", "registered")
PROFILE_VERSIONS = (1, 2)
PROFILE_KEYS = {"version", "kind", "templateId", "subject", "source", "entries", "toc", "verify"}
CONFIRM_KEYS = ("confirmed", "mode", "year", "periodEnd", "currency", "unit",
                "balanceLayout", "blankZero")
CONFIRM_MODES = ("balance", "journal", "fields")
CONFIRM_CURRENCIES = ("CNY", "人民币")


def _acceptance_path():
    return Path(__file__).with_name(ACCEPTANCE_FILE)


_ACCEPTANCE_CACHE = {}
_REPAIRED_ALIASES_CACHE = {}
_REPAIRED_TEMPLATE_ALIASES_CACHE = {}
_GUIDANCE_FILE = Path(__file__).resolve().parents[1] / "docs" / "subject_sources.json"
_GUIDANCE_CACHE = {}


def _guidance_path():
    return _GUIDANCE_FILE


def _repaired_aliases_path():
    return Path(__file__).with_name(REPAIRED_ALIASES_FILE)


def _repaired_template_aliases_path():
    return Path(__file__).with_name(REPAIRED_TEMPLATE_ALIASES_FILE)


def repaired_template_aliases():
    """Return controlled multi-kind surgical repair copy SHA-256 aliases.

    Optional manifest; missing file means no extended repaired copies are
    registered. Cache invalidation follows ``repaired_quote_aliases``.
    """

    path = _repaired_template_aliases_path()
    if not path.is_file():
        return {}
    try:
        st = path.stat()
        cache_key = (str(path), st.st_mtime_ns, st.st_size)
        aliases = _REPAIRED_TEMPLATE_ALIASES_CACHE.get(cache_key)
        if aliases is None:
            aliases = _parse_repaired_aliases(path.read_text("utf8"))
            _REPAIRED_TEMPLATE_ALIASES_CACHE.clear()
            _REPAIRED_TEMPLATE_ALIASES_CACHE[cache_key] = aliases
        return deepcopy(aliases)
    except (OSError, ValueError) as exc:
        _fail("subject_invalid", f"修订模板别名清单无法读取：{exc}")


def repaired_quote_aliases():
    """Return the controlled repaired-copy SHA-256 aliases.

    The file is optional; a missing file means no repaired copy is registered.
    Cache invalidation follows ``_read_acceptance``: any change to path, mtime
    or size reloads, and every caller receives its own deep copy.
    """

    path = _repaired_aliases_path()
    if not path.is_file():
        return {}
    try:
        st = path.stat()
        cache_key = (str(path), st.st_mtime_ns, st.st_size)
        aliases = _REPAIRED_ALIASES_CACHE.get(cache_key)
        if aliases is None:
            aliases = _parse_repaired_aliases(path.read_text("utf8"))
            _REPAIRED_ALIASES_CACHE.clear()
            _REPAIRED_ALIASES_CACHE[cache_key] = aliases
        return deepcopy(aliases)
    except (OSError, ValueError) as exc:
        _fail("subject_invalid", f"修复公式别名清单无法读取：{exc}")


@lru_cache(maxsize=1)
def _parse_repaired_aliases(text):
    data = json.loads(text)
    require(isinstance(data, dict), "修复公式别名清单顶层必须是对象。")
    aliases = data.get("aliases")
    require(isinstance(aliases, dict), "修复公式别名清单缺少 aliases。")
    for key, record in aliases.items():
        require(isinstance(key, str) and re.fullmatch(r"[0-9a-f]{64}", key) is not None,
                "修复公式别名清单的副本 SHA-256 格式错误。")
        require(isinstance(record, dict),
                f"修复公式别名清单条目格式错误：{key[:12]}。")
        original = record.get("originalSha256")
        require(isinstance(original, str)
                and re.fullmatch(r"[0-9a-f]{64}", original) is not None,
                f"修复公式别名清单缺少原始 SHA-256：{key[:12]}。")
    return aliases


def _read_guidance():
    """Read and cache the docs guidance JSON, invalidating on file changes."""

    path = _guidance_path()
    st = path.stat()
    key = (str(path), st.st_mtime_ns, st.st_size)
    data = _GUIDANCE_CACHE.get(key)
    if data is None:
        data = json.loads(path.read_text("utf8"))
        _GUIDANCE_CACHE.clear()
        _GUIDANCE_CACHE[key] = data
    return deepcopy(data)


def _validate_acceptance_record(key, record):
    """Reject a record whose status claims more than its evidence supports.

    A missing manifest is handled by ``_read_acceptance`` as "registered only";
    a malformed or unknown status is a hard error so it can never be read as a
    pass.
    """

    require(isinstance(record, dict), f"验收清单条目格式错误：{key[:12]}。")
    label = record.get("code") or key[:12]
    status = record.get("status")
    require(status in ACCEPTANCE_STATUSES, f"验收清单状态未知：{label} -> {status!r}。")
    require(isinstance(record.get("code"), str) and record["code"],
            f"验收清单缺少 code：{label}。")
    require(isinstance(record.get("name"), str) and record["name"],
            f"验收清单缺少 name：{label}。")
    require(isinstance(record.get("sampleWritten"), bool),
            f"验收清单 sampleWritten 必须是布尔值：{label}。")
    sample = record.get("sample")
    delivery = record.get("fullDelivery")
    if sample is not None:
        require(isinstance(sample, dict), f"验收清单 sample 格式错误：{label}。")
        require(isinstance(sample.get("sourceType"), str) and sample["sourceType"],
                f"验收清单 sample.sourceType 缺失：{label}。")
        for field in ("readbackCells", "formulas", "recalcErrors"):
            value = sample.get(field)
            require(type(value) is int and value >= 0,
                    f"验收清单 sample.{field} 必须是非负整数：{label}。")
        require(record["sampleWritten"] is True,
                f"验收清单有 sample 记录但 sampleWritten 不是 true：{label}。")
    if delivery is not None:
        require(isinstance(delivery, dict) and delivery.get("attempted") is True
                and isinstance(delivery.get("passed"), bool),
                f"验收清单 fullDelivery 必须为 null 或含 attempted=true 与布尔 passed：{label}。")
    if status == "full-passed":
        require(delivery is not None and delivery["passed"] is True,
                f"验收清单标为 full-passed 但缺少完整交付通过记录：{label}。")
        require(sample is not None and sample["recalcErrors"] == 0,
                f"验收清单标为 full-passed 但样本重算仍有错误：{label}。")
    elif status == "blocked":
        has_errors = sample is not None and sample["recalcErrors"] > 0
        intercepted = delivery is not None and delivery["passed"] is False
        require(has_errors or intercepted,
                f"验收清单标为 blocked 但既无重算错误也无交付拦截记录：{label}。")
        require(bool(record.get("blockedReason")) or bool(record.get("knownIssues")),
                f"验收清单标为 blocked 但缺少原因：{label}。")
    elif status == "sample-written":
        require(record["sampleWritten"] is True and sample is not None
                and sample["recalcErrors"] == 0,
                f"验收清单标为 sample-written 但缺少 0 错误样本记录：{label}。")
    else:  # registered
        require(record["sampleWritten"] is False and sample is None and delivery is None,
                f"验收清单标为 registered 但已带样本或交付记录：{label}。")
    if delivery is not None and delivery["passed"] is True:
        require(status == "full-passed",
                f"验收清单有完整交付通过记录但状态不是 full-passed：{label}。")
    if delivery is not None and delivery["passed"] is False:
        require(status == "blocked",
                f"验收清单有完整交付被拦截记录但状态不是 blocked：{label}。")


def _read_acceptance():
    """Load the manifest; a missing file means no template has acceptance evidence."""

    path = _acceptance_path()
    if not path.is_file():
        return {}, False
    try:
        st = path.stat()
        cache_key = (str(path), st.st_mtime_ns, st.st_size)
        records = _ACCEPTANCE_CACHE.get(cache_key)
        if records is None:
            records = _parse_acceptance(path.read_text("utf8"))
            _ACCEPTANCE_CACHE.clear()
            _ACCEPTANCE_CACHE[cache_key] = records
        return deepcopy(records), True
    except (OSError, ValueError) as exc:
        _fail("subject_invalid", f"验收清单无法读取：{exc}")


@lru_cache(maxsize=1)
def _parse_acceptance(text):
    data = json.loads(text)
    require(isinstance(data, dict), "验收清单顶层必须是对象。")
    records = data.get("templates")
    require(isinstance(records, dict), "验收清单缺少 templates。")
    for key, record in records.items():
        _validate_acceptance_record(key, record)
    return records


def _acceptance_record(key, item, records, loaded):
    record = records.get(key)
    if record is None:
        return {
            "templateId": key[:12],
            "code": item["code"],
            "name": item["name"],
            "status": "registered",
            "sampleWritten": False,
            "sample": None,
            "fullDelivery": None,
            "knownIssues": [
                "验收清单未登记该模板，未形成实写或交付证据。" if loaded
                else "验收清单缺失，无法确认实写与交付证据。"
            ],
            "blockedReason": None,
            "evidence": None,
        }
    require(record.get("code") == item["code"] and record.get("name") == item["name"],
            f"验收清单与模板目录不一致：{key[:12]}。")
    return record


def _acceptance_key(template_id):
    if template_id in catalog():
        return template_id
    matches = [key for key in catalog() if key.startswith(template_id)]
    require(len(matches) == 1, f"无法在模板目录中定位 templateId：{template_id}。")
    return matches[0]


def _acceptance_summary(records, loaded):
    records = list(records)
    samples = [record["sample"] for record in records if record.get("sample")]
    deliveries = [record["fullDelivery"] for record in records if record.get("fullDelivery")]
    return {
        "manifest": "loaded" if loaded else "missing",
        "total": len(records),
        "statusCounts": {
            status: sum(1 for record in records if record["status"] == status)
            for status in ACCEPTANCE_STATUSES
        },
        "sampleWritten": sum(1 for record in records if record["sampleWritten"]),
        "sampleReadbackCells": sum(sample["readbackCells"] for sample in samples),
        "sampleFormulas": sum(sample["formulas"] for sample in samples),
        "sampleRecalcErrors": {
            "filesWithErrors": sum(1 for sample in samples if sample["recalcErrors"] > 0),
            "filesWithoutErrors": sum(1 for sample in samples if sample["recalcErrors"] == 0),
        },
        "fullDelivery": {
            "attempted": len(deliveries),
            "passed": sum(1 for delivery in deliveries if delivery["passed"]),
            "failed": sum(1 for delivery in deliveries if not delivery["passed"]),
        },
    }


def _classify_template_digest(digest):
    """Map a template SHA-256 to ``(original_key, is_repaired_copy, digest)``.

    Returns ``None`` when the digest is neither a registered 2024 original nor
    a registered controlled repaired copy.  The lookup is always performed
    against a freshly computed digest; nothing about the file hash is cached
    across calls.
    """

    layouts = catalog()
    if digest in layouts:
        return digest, False, digest
    record = repaired_quote_aliases().get(digest)
    if record is not None:
        original = record.get("originalSha256") if isinstance(record, dict) else None
        require(isinstance(original, str) and original in layouts,
                "修复副本登记的原始模板不在 2024 原版目录中。")
        return original, True, digest
    tpl_record = repaired_template_aliases().get(digest)
    if tpl_record is not None:
        original = tpl_record.get("originalSha256") if isinstance(tpl_record, dict) else None
        require(isinstance(original, str) and original in layouts,
                "修订模板副本登记的原始模板不在 2024 原版目录中。")
        return original, True, digest
    return None


def _resolve_template_key(path):
    """Return ``(original_key, is_repaired_copy, actual_digest)`` for a template.

    A file is accepted only when its exact SHA-256 is either a registered 2024
    original or a registered controlled repaired copy whose original is in the
    catalog.  Any byte-level change to a copy is rejected immediately.
    """

    require(path.is_file(), "找不到模板。")
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    resolved = _classify_template_digest(digest)
    if resolved is None:
        require(False, "模板与登记的 2024 原版不一致，请先核实版本和输入区域。")
    return resolved


def identify(path):
    original_key, _is_repaired_copy, _digest = _resolve_template_key(path)
    return original_key[:12], catalog()[original_key]


_DEFAULT_IDENTIFY = identify


_LEGACY_AMOUNT_TITLE = re.compile(
    r"(期初数|期末数|未审数|期初金额|期末金额|本期借方|本期贷方|账户余额|"
    r"本期发生额|上期发生额|金额)"
)
# Title-only coercion cannot distinguish HN's "本年数/上年数" columns, which mix
# money, share counts and coefficients, so those generic headings stay text.
_AMOUNT_TITLE_HINTS = (
    "金额", "余额", "发生额", "原值", "原价", "成本", "收入", "支出", "费用",
    "损失", "收益", "准备", "折旧", "摊销", "公允价值", "账面价值", "计税基础",
    "本金", "借款", "期初数", "期末数", "未审数", "审定数", "末审数", "上期数",
    "本期数", "调整额", "调整数", "借方", "贷方", "摊余", "未审报表数",
    "审计调整", "重分类调整", "重类分调整", "企业调整", "自行调整", "期初调整",
    "新准则调整", "影响数", "本期增加", "本期减少", "本期合计", "变动额",
    "利息", "租赁付款额", "面值", "净值", "税额", "价款", "残值",
)
_NON_AMOUNT_TITLE_HINTS = (
    "比例", "比率", "率", "%", "数量", "面积", "年份", "年度", "日期", "期限", "年限", "月数", "天数",
    "阶段", "层次", "级次", "性质", "说明", "依据", "方法", "方式",
    "名称", "编号", "编码", "代码", "账号", "摘要", "条件", "用途", "是否", "类型", "类别",
    "地点", "所在", "币种", "索引", "证据", "备注", "情况", "内容", "单位",
    "银行名称", "开户银行", "贷款银行", "借款银行", "银行账号", "合同编号", "保障",
    "借款日", "到期日", "原因", "事项", "结论",
)
_NON_AMOUNT_TITLE_ENDINGS = ("日", "月份", "时间", "期间", "分类")


def _is_amount_title(title):
    """Return True when a column heading denotes an amount rather than a label.

    The old exact-title list missed common audited-workpaper headings such as
    期初余额/审定金额/期初调整金额/账面余额.  A text number like "1,234.56"
    would therefore be written as text and silently ignored by SUM formulas.
    Non-money lookalikes (数量、比例、分类、计量层次) are excluded explicitly.
    """

    raw = str(title)
    if _LEGACY_AMOUNT_TITLE.fullmatch(raw):
        return True
    text = "".join(raw.split()).rstrip("：:")
    if not text:
        return False
    if any(hint in text for hint in _NON_AMOUNT_TITLE_HINTS):
        return False
    if text.endswith(_NON_AMOUNT_TITLE_ENDINGS):
        return False
    return any(hint in text for hint in _AMOUNT_TITLE_HINTS)


def _parse_period_end(value, label="目录 periodEnd"):
    text = str(value).strip()
    if re.fullmatch(r"\d{8}", text):
        try:
            return datetime.strptime(text, "%Y%m%d").date()
        except ValueError:
            _fail("subject_invalid", label + " 必须是有效日期（例如 2026/12/31）。")
    for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%Y.%m.%d", "%Y年%m月%d日"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    _fail("subject_invalid", label + " 必须是有效日期（例如 2026/12/31）。")


def _integer_part(value, label):
    from .excel_common import _number_value

    number = Decimal(str(_number_value(value, label)))
    require(number == number.to_integral_value(), label + " 必须是整数。")
    return int(number)


def _date_part(value, label):
    if isinstance(value, str):
        value = re.sub(r"(?:月|日)\s*$", "", value.strip()).strip()
    return _integer_part(value, label)


def scan_preflights(*args, **kwargs):
    from .external_functions import scan_preflights as _scan_preflights

    return _scan_preflights(*args, **kwargs)


def describe(template=None):
    result = {"command": "subjects", "passed": True}
    records, loaded = _read_acceptance()
    if not template:
        joined = []
        templates = []
        for key, item in catalog().items():
            record = _acceptance_record(key, item, records, loaded)
            joined.append(record)
            templates.append(
                {"templateId": key[:12], "code": item["code"], "name": item["name"],
                 "balance": any(r[3] for t in item["tables"].values() for r in t["ranges"]),
                 "journal": any(t.get("journal") for t in item["tables"].values()),
                 "status": record["status"]}
            )
        result["templates"] = templates
        result["acceptance"] = _acceptance_summary(joined, loaded)
    else:
        template_path = Path(template)
        if identify is _DEFAULT_IDENTIFY:
            # Single read + SHA-256 for the whole describe(): resolve once and
            # reuse the original key, repaired-copy flag and actual digest.
            # Never cache this digest across calls: any byte-level tamper must
            # be rejected on the very next call even with restored mtime/size.
            original_key, is_repaired_copy, actual_digest = _resolve_template_key(
                template_path
            )
            template_id = original_key[:12]
            layout = catalog()[original_key]
        else:
            # Callers/tests may patch identify() with a synthetic layout for an
            # unregistered fixture workbook; that path is intentionally left
            # unannotated, but still reads (and hashes) the file exactly once.
            template_id, layout = identify(template_path)
            is_repaired_copy = False
            actual_digest = hashlib.sha256(template_path.read_bytes()).hexdigest()
            resolved = _classify_template_digest(actual_digest)
            if resolved is not None:
                _original_key, is_repaired_copy, actual_digest = resolved
        key = _acceptance_key(template_id)
        try:
            blank_errors = lookup_blank_errors(key)
        except ValueError as exc:
            _fail("subject_invalid", f"空白副本诊断记录无效：{exc}")
        broken_refs = []
        broken_ref_details = {"actualErrorLocations": [], "latentLocations": []}
        quotes, external = scan_preflights(
            template_path,
            blank_errors,
            broken_refs=broken_refs,
            broken_ref_details=broken_ref_details,
        )
        result.update(layout, templateId=template_id,
                      formulaPreflight={"ifCurlyQuoteLocations": quotes,
                                        "brokenReferenceLocations": broken_refs,
                                        "brokenReferenceBreakdown": broken_ref_details},
                      externalFunctionPreflight=external,
                      guidance=_read_guidance()[layout["code"]],
                      blankRecalcErrors=blank_errors,
                      acceptance=deepcopy(_acceptance_record(key, layout, records, loaded)))
        if is_repaired_copy:
            quote_record = repaired_quote_aliases().get(actual_digest)
            if quote_record is not None:
                result["quoteRepairedCopy"] = True
                result["repairedCopySha256"] = actual_digest[:12]
                repaired_locations = quote_record.get("repairedLocations", [])
                result["repairedQuoteLocations"] = (
                    list(repaired_locations)
                    if isinstance(repaired_locations, (list, tuple))
                    else []
                )
            else:
                tpl_record = repaired_template_aliases().get(actual_digest) or {}
                result["templateRepairedCopy"] = True
                result["repairedCopySha256"] = actual_digest[:12]
                result["repairKinds"] = list(tpl_record.get("repairKinds") or [])
                result["repairedFormulaLocations"] = list(tpl_record.get("repairedFormulaLocations") or [])
                result["removedFormulaLocations"] = list(tpl_record.get("removedFormulaLocations") or [])
    return result


def cents(value, label):
    from .excel_common import _number_value

    if value is None or value == "":
        return 0
    n = Decimal(str(_number_value(value, label))) * 100
    require(n == n.to_integral_value() and abs(n) < 10**15, label + " 金额精度不符合分。")
    return int(n)


def code_text(value):
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def is_balance_header(row):
    return row[:2] == ("科目编码", "科目名称") and row[4:6] == ("期初余额", "期初余额")


def balances(rows, wanted):
    found = {}
    by_code = {code for code, _ in wanted}
    last = None
    header = False
    for i, row in enumerate(rows, 1):
        if is_balance_header(row):
            require(not header, "余额表重复表头。")
            last = row
            continue
        if last:
            require(last[3:] == ("币种", "期初余额", "期初余额", "本期借方", "本期贷方", "期末余额", "期末余额")
                    and row[4:] == ("借方", "贷方", "本期借方", "本期贷方", "借方", "贷方"),
                    "余额表借贷或期间列不匹配。")
            if any(aux is not None for _, aux in wanted):
                require(row[2] == "辅助核算", "余额表缺少辅助核算列。")
            last, header = None, True
            continue
        code = code_text(row[0])
        if not header or code not in by_code:
            continue
        label = f"余额表第 {i} 行"
        key = (code, None) if (code, None) in wanted else (code, row[2])
        if key not in wanted:
            continue
        require(key not in found, label + " 科目编码重复，请指定唯一的辅助核算。")
        require(row[3] in ("人民币", "CNY", "本币") and row[1] == wanted[key],
                label + " 币种或科目名称不匹配。")
        require(any(x not in (None, "") for x in row[4:]), label + " 缺少金额。")
        od, oc, dr, cr, ed, ec = [cents(x, label) for x in row[4:]]
        require(od - oc + dr - cr == ed - ec, label + " 期初加借方减贷方与期末不符。")
        found[key] = (i, od - oc, dr, cr, ed - ec)
    require(header and not last and found.keys() == wanted.keys(), "余额表表头或指定编码缺失。")
    return found


def is_journal_header(row):
    return row[:2] == ("月", "日") and row[4:7] == ("摘要", "科目编码", "科目名称")


def journals(rows, wanted, period_end=None):
    net = defaultdict(int)
    header = skipped = records = period_checked = 0
    previous = ()
    for i, row in enumerate(rows, 1):
        if is_journal_header(row):
            require(not header and row[9:] == ("原币", "本币", "原币", "本币")
                    and (i == 1 or previous[9:] == ("借方", "借方", "贷方", "贷方")),
                    "序时账表头重复或本币借贷列不符。")
            header = i
        previous = row
        if not header:
            continue
        code = code_text(row[5])
        if code not in wanted:
            continue
        label = f"序时账第 {i} 行"
        if period_end is not None:
            require(row[0] not in (None, "") and row[1] not in (None, ""),
                    label + " 缺少月/日，无法核对期间。")
            month = _date_part(row[0], label + " 月")
            day = _date_part(row[1], label + " 日")
            try:
                row_date = date(period_end.year, month, day)
            except ValueError:
                _fail("subject_invalid", label + " 月/日不是同年有效日期。")
            require(row_date <= period_end, label + " 日期晚于目录期间截止日。")
            period_checked += 1
        desc = str(row[4] or "").strip()
        require(not desc.startswith("="), label + " 摘要为公式。")
        if "结转" in desc:
            require(desc == "期间损益结转" or re.fullmatch(r"(期末|月末|年末)?结转(本期|本月|本年)?(损益|利润)", desc),
                    label + " 结转范围待确认。")
            skipped += 1
            continue
        require(row[10] is not None or row[12] is not None, label + " 缺少本币金额。")
        net[code] += cents(row[10], label) - cents(row[12], label)
        records += 1
    require(header and set(net) == wanted, "序时账表头或指定编码发生额缺失。")
    return net, {"records": records, "closingSkipped": skipped,
                 "periodChecked": period_checked}


def build_plan(template, data, profile, toc, *, ledgers=None):
    from openpyxl import load_workbook

    template_id, layout = identify(template)
    require(profile.get("templateId") == template_id and profile.get("subject") == layout["code"],
            "科目或版本不匹配，请用 subjects --template 查看 templateId。")
    version = profile.get("version", 1)
    require(type(version) is int and version in PROFILE_VERSIONS,
            "profile.version 只允许整数 1 或 2。")
    allowed = set(PROFILE_KEYS)
    if version == 2:
        require("confirm" in profile, "profile.version=2 必须提供 confirm 确认块。")
        allowed.add("confirm")
    else:
        require("confirm" not in profile, "profile.version=1 不允许 confirm 确认块。")
    require(not profile.keys() - allowed, "subject 配置含未支持的字段。")
    entries = profile.get("entries")
    require(isinstance(entries, list) and entries, "需要非空 entries。")
    require(data.suffix.lower() in (".xlsx", ".xlsm"), "subject 来源须为 xlsx 或 xlsm。")
    source, read_rows = ledgers.source(data) if ledgers is not None else (data, None)
    book = load_workbook(source, read_only=True, data_only=False, keep_links=False)
    try:
        plan = _compile(book, layout, profile, entries, toc, read_rows=read_rows)
        missing = [k for k in ("company", "periodEnd") if k in layout["toc"] and not toc.get(k)]
        if missing:
            plan["warnings"] = ["目录尚未提供 " + "、".join(missing) + "，请核对主体及期间。"]
        return plan
    finally:
        book.close()


def _validate_confirm(confirm, mode, toc):
    """Validate the v2 confirm block and return the safe declaration summary."""

    require(isinstance(confirm, dict), "confirm 确认块必须是对象。")
    missing = [key for key in CONFIRM_KEYS if key not in confirm]
    require(not missing, "confirm 缺少字段：" + "、".join(missing) + "。")
    require(not confirm.keys() - set(CONFIRM_KEYS), "confirm 含未支持的字段。")
    require(confirm["confirmed"] is True, "confirm.confirmed 必须为 true。")
    require(isinstance(confirm["mode"], str) and confirm["mode"] in CONFIRM_MODES,
            "confirm.mode 只允许 balance、journal 或 fields。")
    require(confirm["mode"] == mode, "confirm.mode 必须与 entries 推导出的模式一致。")
    year = confirm["year"]
    require(type(year) is int and 1900 <= year <= 9999,
            "confirm.year 必须是 1900 至 9999 的整数。")
    period_end = _parse_period_end(confirm["periodEnd"], "confirm.periodEnd")
    require(period_end.year == year, "confirm.periodEnd 的年份必须与 confirm.year 一致。")
    if toc.get("periodEnd"):
        require(_parse_period_end(toc["periodEnd"]) == period_end,
                "toc.periodEnd 必须与 confirm.periodEnd 为同一日期。")
    require(confirm["currency"] in CONFIRM_CURRENCIES, "confirm.currency 只允许 CNY 或 人民币。")
    require(confirm["unit"] == "yuan", "confirm.unit 必须为 yuan。")
    require(confirm["balanceLayout"] == "split", "confirm.balanceLayout 必须为 split。")
    require(confirm["blankZero"] is True, "confirm.blankZero 必须为 true。")
    return {
        "version": 2,
        "mode": mode,
        "year": year,
        "periodEnd": period_end.isoformat(),
        "currency": confirm["currency"],
        "unit": confirm["unit"],
        "balanceLayout": confirm["balanceLayout"],
        "blankZero": confirm["blankZero"],
    }


def _build_coverage(mode, entries, tables, period_checked=0, confirmation=None):
    checks = [
        {"key": "template_fingerprint", "status": "passed",
         "note": "模板 SHA-256 与登记清单一致。"},
        {"key": "input_region", "status": "passed",
         "note": "只使用已登记的空白输入区。"},
    ]
    if mode == "balance":
        checks.append({
            "key": "ledger_row_tieout", "status": "passed",
            "note": "已核对选中余额行的期初加借方减贷方与期末一致（按分）。",
        })
        period_scope = {
            "key": "period_scope", "status": "not_evaluated",
            "note": "余额表来源期间未与目录对照；请核实报表日。",
        }
        if confirmation is not None:
            period_scope.update(accepted=True, acceptedBy="confirm.periodEnd")
        checks.append(period_scope)
    elif mode == "journal":
        checks.append({
            "key": "journal_code_scope", "status": "passed",
            "note": "按完整科目编码归集；指定编码须全部出现。",
        })
        checks.append({
            "key": "period_upper_bound", "status": "passed", "rowsChecked": period_checked,
            "note": "已按目录 periodEnd 所在年份解释所选编码行的月/日，并核对不晚于截止日。",
        })
        period_year = {
            "key": "period_year", "status": "not_evaluated",
            "note": "序时账格式没有年份列，无法独立确认年份；非自然年或跨年数据须人工核实。",
        }
        if confirmation is not None:
            period_year.update(accepted=True, acceptedBy="confirm.year")
        checks.append(period_year)
    else:
        checks.append({
            "key": "source_cell_validity", "status": "passed",
            "note": "来源格存在、非空、非公式、非错误。",
        })
        period_scope = {
            "key": "period_scope", "status": "not_evaluated",
            "note": "未校验来源报表期间。",
        }
        if confirmation is not None:
            period_scope.update(accepted=True, acceptedBy="confirm.periodEnd")
        checks.append(period_scope)
    checks.extend([
        {"key": "label_semantics", "status": "not_evaluated",
         "note": "未将模板项目或辅助项标签与来源科目名称做语义匹配。"},
        {"key": "unselected_rows", "status": "not_evaluated",
         "note": "只检查 entries 中选定的行；其他行和工作表未检查。"},
        {"key": "post_fill_recalculation", "status": "not_evaluated",
         "note": "模板重算、公式保真和独立审核在填写阶段检查；本 coverage 仅覆盖计划阶段。"},
    ])
    return {
        "scope": "plan",
        "mode": mode,
        "selectedRows": len(entries),
        "tables": sorted(tables),
        "checks": checks,
    }


def _compile(book, layout, profile, entries, toc, *, read_rows=None):
    from openpyxl.utils import column_index_from_string

    from .excel_common import _convert_fixed_value, _parse_source_ref, _read_cells

    source = profile.get("source", {})
    require(isinstance(source, dict) and not source.keys() - {"sheet"}, "source 只支持 sheet。")
    sheet = source.get("sheet") or (book.sheetnames[0] if len(book.sheetnames) == 1 else None)
    require(sheet in book.sheetnames, "请指定唯一来源工作表 source.sheet。")
    selected = {}
    lines = []
    chosen_rows = set()
    refs = {}
    amount_targets = set()
    journal_codes = set()
    for i, entry in enumerate(entries):
        label = f"entries[{i}]"
        require(isinstance(entry, dict) and not entry.keys() - {"sheet", "row", "balance", "journal", "fields"},
                label + " 含不支持的字段。")
        tab, row = entry.get("sheet"), entry.get("row")
        require(isinstance(tab, str) and tab in layout["tables"] and type(row) is int,
                label + " 表名或行号不匹配。")
        require((tab, row) not in chosen_rows, label + " 同一目标行的字段请合并到一个条目。")
        chosen_rows.add((tab, row))
        table = layout["tables"][tab]
        block = next((b for b in table["ranges"] if b[0] <= row <= b[1]), None)
        require(block, label + " 目标行未登记。")
        if block[3]:
            amount_targets.update((tab, row, col) for col in block[3][:3])
        if row in table.get("journal", {}).get("rows", []):
            amount_targets.add((tab, row, table["journal"]["column"]))
        fields = entry.get("fields", {})
        require(isinstance(fields, dict) and (fields or "balance" in entry or "journal" in entry),
                label + " 缺少取数规则。")
        for col, ref in fields.items():
            require(col in block[2].split(","), label + " 目标列不在空白输入区。")
            require((tab, row, col) not in refs, label + " 重复引用目标。")
            refs[tab, row, col] = _parse_source_ref(book, sheet, ref, label)
        if "balance" in entry:
            spec = entry["balance"]
            require(block[3] and isinstance(spec, dict) and set(spec) in ({"code", "name"}, {"code", "name", "aux"})
                    and all(isinstance(x, str) and x.strip() for x in spec.values()),
                    label + " 此行无法套用余额表，或缺少 code、name。")
            key = (spec["code"], spec.get("aux"))
            require(key not in selected, label + " 余额表编码及辅助项重复使用。")
            selected[key] = spec["name"]
        if "journal" in entry:
            spec = entry["journal"]
            require(row in table.get("journal", {}).get("rows", []) and isinstance(spec, dict)
                    and set(spec) == {"codes", "direction"} and spec["direction"] in ("借", "贷"),
                    label + " 需选择已登记损益行、编码及列报方向。")
            codes = spec["codes"]
            require(isinstance(codes, list) and codes, label + " 需指定完整编码。")
            for code in codes:
                require(isinstance(code, str) and code.strip() and code not in journal_codes,
                        label + " 编码无效或重复。")
                journal_codes.add(code)
        lines.append((tab, row, table, block[3], entry))

    require(not (selected and journal_codes), "单次填写只允许一种账簿。")
    mode = "balance" if selected else ("journal" if journal_codes else "fields")
    confirmation = None
    if profile.get("version", 1) == 2:
        confirmation = _validate_confirm(profile.get("confirm"), mode, toc)
    period_end = None
    if journal_codes:
        require("periodEnd" in layout["toc"],
                "该模板目录未登记 periodEnd，不能记录和核对序时账期间。")
        require(toc.get("periodEnd"),
                "序时账取数必须在 profile.toc 或 --set 提供 periodEnd（例如 2026/12/31）。")
        period_end = _parse_period_end(toc["periodEnd"])

    def ledger_rows(width):
        if read_rows is not None:
            return read_rows(book[sheet], width)
        return book[sheet].iter_rows(max_col=width, values_only=True)

    balance = balances(ledger_rows(10), selected) if selected else {}
    net, stats = journals(ledger_rows(13), journal_codes, period_end) if journal_codes else ({}, None)
    cells = _read_cells(book, refs.values())
    jobs = defaultdict(lambda: defaultdict(list))
    totals, used = [], set()
    skipped = 0
    skipped_targets = []

    def put(tab, row, col, value, *, amount=False):
        nonlocal skipped
        target = (tab, row, col)
        require(target not in used, f"{tab}!{col}{row} 重复写入。")
        used.add(target)
        if amount and value == 0:
            skipped += 1
            skipped_targets.append((tab, row, column_index_from_string(col)))
            return
        value, text = _convert_fixed_value(value, text_flag=None, label=f"{tab}!{col}{row}", from_source=True)
        jobs[tab][row].append({"col": column_index_from_string(col) - 1, "value": value, "text": text})

    for field, value in toc.items():
        require(field in layout["toc"], "目录没有对应的空白登记格。")
        addr = layout["toc"][field]
        put("目录", int(addr[1:]), addr[0], value)
    for (tab, row, col), ref in refs.items():
        cell = cells.get(ref)
        require(cell is not None and cell.data_type not in ("f", "e"), "来源缺失、含公式或 Excel 错误。")
        title = layout["tables"][tab]["columns"][col]
        value = cell.value
        is_money = (tab, row, col) in amount_targets or _is_amount_title(title)
        if is_money:
            require(value not in (None, ""), "金额来源为空。")
            value = Decimal(cents(value, f"{tab}!{col}{row}")) / 100
        put(tab, row, col, value, amount=is_money)
    for tab, row, table, roll, entry in lines:
        if "balance" in entry:
            spec = entry["balance"]
            src_row, start, dr, cr, end = balance[spec["code"], spec.get("aux")]
            for col in entry.get("fields", {}):
                src_sheet, src_index, _ = refs[tab, row, col]
                require(src_sheet != sheet or src_index == src_row,
                        f"{tab} 第 {row} 行来源与余额表选中行不一致。")
            sign = 1 if roll[4] == "借" else -1
            for col, amount in zip(roll[:3], (sign * start, dr, cr)):
                put(tab, row, col, Decimal(amount) / 100, amount=True)
            totals.append({"sheet": tab, "addr": roll[3] + str(row), "cents": sign * end})
        if "journal" in entry:
            spec = entry["journal"]
            amount = sum(net[code] for code in spec["codes"]) * (1 if spec["direction"] == "借" else -1)
            j = table["journal"]
            put(tab, row, j["column"], Decimal(amount) / 100, amount=True)
            totals.append({"sheet": tab, "addr": j["check"] + str(row), "cents": amount})
    jobs = [{"sheet": tab, "plan": [{"row": row - 1, "cells": values} for row, values in rows.items()]}
            for tab, rows in jobs.items()]
    plan = {"ok": True, "jobs": jobs, "cellCount": len(used) - skipped, "totals": totals,
            "current": stats, "skippedZeroAmounts": skipped,
            "skippedZeroTargets": skipped_targets,
            "subjectCode": layout["code"], "subjectName": layout["name"],
            "checks": [{"label": "模板版本和输入区匹配", "ok": True}],
            "coverage": _build_coverage(
                mode, entries, {tab for tab, _ in chosen_rows},
                stats["periodChecked"] if stats else 0,
                confirmation,
            )}
    if confirmation is not None:
        plan["confirmation"] = confirmation
    return plan
