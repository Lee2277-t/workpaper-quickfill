#!/usr/bin/env python3
"""Render and verify the shared-defect repair pack for template maintainers.

Only repository files are read: the checked-in evidence table, the broken
reference review, the blank recalculation errors, the acceptance manifest and
the subject layout catalog.  No original template binary, desktop Excel
instance, external service or temporary directory is opened.

Usage:
    python -B scripts/render_maintainer_pack.py build
    python -B scripts/render_maintainer_pack.py check

``build`` writes docs/maintainer-defect-pack.md.  ``check`` rebuilds the same
text in memory and exits non-zero when the checked-in document is missing or
stale.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import defaultdict
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
EVIDENCE_PATH = ROOT / "docs" / "maintainer-defects-evidence.json"
BROKEN_REF_REVIEW_PATH = ROOT / "docs" / "broken-ref-review.md"
BLANK_ERRORS_PATH = ROOT / "workpaper_quickfill" / "blank_errors.json"
ACCEPTANCE_PATH = ROOT / "workpaper_quickfill" / "subject_acceptance.json"
LAYOUTS_PATH = ROOT / "workpaper_quickfill" / "subject_layouts.json"
PACK_PATH = ROOT / "docs" / "maintainer-defect-pack.md"

PATTERN_ORDER = (
    "confirmation-control-d38",
    "directory-index-other",
    "alternative-key-test-c28",
    "bad-debt-reversal",
    "disclosure-trial-balance",
    "je-program-h35-h38",
    "construction-contract-d80-g80",
    "aging-analysis-o24",
)
PATTERN_COUNTS = {
    "confirmation-control-d38": (19, 19, 0),
    "directory-index-other": (13, 13, 0),
    "alternative-key-test-c28": (7, 7, 0),
    "bad-debt-reversal": (7, 7, 0),
    "disclosure-trial-balance": (22, 10, 12),
    "je-program-h35-h38": (4, 0, 4),
    "construction-contract-d80-g80": (4, 0, 4),
    "aging-analysis-o24": (1, 1, 0),
}
VLOOKUP_COUNTS = {"FF": 14, "HK": 5, "HO": 7}
SUM_RANGE_LIVE_COUNTS = {
    "FB": 9,
    "FG": 2,
    "HL": 4,
    "KK": 10,
    "HQ": 1,
    "EH": 6,
    "EQ": 4,
    "EU": 2,
    "KJ": 4,
    "KF": 4,
    "EI3": 16,
}
SUM_RANGE_HISTORICAL_COUNTS = {"HN": 2}

FORENSIC_CLUSTER_ORDER = (
    "c28-merged-slave-ghost",
    "d38-confirmation-index-label",
    "eb-ki-custody-index-label",
    "vlookup-deleted-mapping-col",
)
FORENSIC_CLUSTER_COUNTS = {
    "c28-merged-slave-ghost": (7, 7),
    "d38-confirmation-index-label": (19, 19),
    "eb-ki-custody-index-label": (3, 3),
    "vlookup-deleted-mapping-col": (3, 26),
}
SINGLE_POINT_CLUSTER_IDS = (
    "c28-merged-slave-ghost",
    "d38-confirmation-index-label",
    "eb-ki-custody-index-label",
)
C28_MERGED_RANGE = "A28:C28"
C28_MASTER_CELL = "A28"
C28_MASTER_LABEL = "四、期末余额"
C28_GHOST_CELL = "C28"
C28_GHOST_FORMULA = "=C5+#REF!-#REF!"
C28_VISIBLE_CELL = "D28"
C28_VISIBLE_FORMULA = "=D5+D6-D16"
C28_VISIBLE_FORMULA_WITH_MERGE = "=D5-D6+D16"
C28_VISIBLE_MERGED_RANGE = "D28:E28"
C28_VISIBLE_MERGED_TEMPLATES = frozenset({"5798edc01132", "2c4ce1df20b2"})
D38_SHEET = "函证程序实施过程控制检查表"
D38_CELL = "D38"
D38_FORMULA = "=目录!#REF!"
D38_HEALTHY_EXAMPLES = {
    "40514c3e6e3b": ("EA", "EA 货币资金（新准则）.xlsx", "EA3-1-3"),
    "a5b068510087": ("EC", "EC 应收票据（新准则）.xlsx", "EC5-4"),
    "79cb972762db": ("ED", "ED 应收账款（新准则）.xlsx", "ED3-4"),
}
EB_KI_PROCEDURE_TEXT = (
    "(6) 对在外保管的…应查阅有关保管的文件，向保管人函证，复核并记录函证结果"
)
EB_KI_LOWER_PLAIN_TEXT_INDEX = "AC10-3"
EB_KI_TEMPLATES = {
    "31ad68ad2114": {
        "code": "EB",
        "name": "EB 交易性金融资产（新准则）.xlsx",
        "cell": "F33",
        "upperIndexRange": "F31:F32",
        "upperIndexFormula": "=目录!$D$44",
        "upperIndexTarget": "EB7",
    },
    "8d89a0fc3bd3": {
        "code": "EB",
        "name": "EB 交易性金融资产（旧准则）.xlsx",
        "cell": "F32",
        "upperIndexRange": "F30:F31",
        "upperIndexFormula": "=目录!$D$41",
        "upperIndexTarget": "EB.7",
    },
    "a9cb8320bf22": {
        "code": "KI",
        "name": "KI 其他非流动金融资产（新准则）.xlsx",
        "cell": "F33",
        "upperIndexRange": "F31:F32",
        "upperIndexFormula": "=目录!$D$43",
        "upperIndexTarget": "KI7",
    },
}
VLOOKUP_HEALTHY_EXAMPLE = {
    "templateId": "9769a3f7c95a",
    "code": "HJ",
    "name": "HJ 营业外收入.xlsx",
    "sheet": "审定表",
    "tableArray": "$B$38:$C$50",
    "tableArrayColumns": 2,
    "colIndexNum": 2,
    "mappingColumn": "C",
    "mappingColumnLabel": "映射号",
}

ABS_PATH_RE = re.compile(
    "(?i)(?:[A-Za-z]:[\\\\/]|/" + "Users/|/" + "home/)"
)


def _read_json(path: Path):
    return json.loads(path.read_text(encoding="utf-8"))


def _read_text(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def _natural_key(value: str):
    return tuple(int(part) if part.isdigit() else part for part in re.split(r"(\d+)", value))


def _table_rows(text: str):
    for line in text.splitlines():
        stripped = line.strip()
        if not (stripped.startswith("|") and stripped.endswith("|")):
            continue
        cells = [cell.strip() for cell in stripped[1:-1].split("|")]
        if cells:
            yield cells


def _normalize(value: str) -> str:
    return re.sub(r"[`*\s]", "", str(value))


def parse_broken_ref_review(text: str):
    """Parse the global totals and per-pattern review counts."""

    match = re.search(r"(\d+)\s*份模板、(\d+)\s*个含真正", text)
    tokens_match = re.search(r"合计\s*(\d+)\s*个\s*`#REF!`\s*token", text)
    if not match or not tokens_match:
        raise ValueError("broken-ref-review 缺少 34/77 或 94 token 汇总数据")

    totals = {}
    groups = defaultdict(lambda: {"count": 0, "actual": 0, "latent": 0})

    def group_for(label: str):
        if "函证程序实施过程控制检查表" in label and "D38" in label:
            return "confirmation-control-d38"
        if "目录/索引号断链" in label:
            return "directory-index-other"
        if "替代/重点测试" in label:
            return "alternative-key-test-c28"
        if "坏账准备" in label:
            return "bad-debt-reversal"
        if any(token in label for token in ("披露5", "披露4-2", "披露1", "本期试算平衡表")):
            return "disclosure-trial-balance"
        if "建造合同" in label:
            return "construction-contract-d80-g80"
        if "JE程序表" in label:
            return "je-program-h35-h38"
        if "应收账款账龄分析表" in label:
            return "aging-analysis-o24"
        return None

    for cells in _table_rows(text):
        if len(cells) < 3:
            continue
        raw_label = cells[0]
        label = _normalize(raw_label)
        if "当前实际" in raw_label and "A：" in raw_label:
            totals["actual"] = int(_normalize(cells[1]))
        elif "当前未触发的坏引用" in raw_label and "B：" in raw_label:
            totals["latent"] = int(_normalize(cells[1]))
        elif label.startswith("B-IF"):
            totals["latent_if"] = int(_normalize(cells[1]))
        elif label.startswith("B-SUMIF"):
            totals["latent_sumif"] = int(_normalize(cells[1]))
        if len(cells) >= 4 and re.fullmatch(r"\d+", _normalize(cells[1])):
            group_id = group_for(label)
            if group_id is not None:
                groups[group_id]["count"] += int(_normalize(cells[1]))
                groups[group_id]["actual"] += int(_normalize(cells[2]))
                groups[group_id]["latent"] += int(_normalize(cells[3]))

    required = {"actual", "latent", "latent_if", "latent_sumif"}
    if not required <= set(totals):
        raise ValueError("broken-ref-review 缺少实际/潜在分类计数")
    if set(groups) != set(PATTERN_ORDER):
        missing = sorted(set(PATTERN_ORDER) - set(groups))
        raise ValueError("broken-ref-review 缺少共享模式计数：" + ", ".join(missing))
    if sum(item["count"] for item in groups.values()) != int(match.group(2)):
        raise ValueError("broken-ref-review 模式处数合计与 77 不相符")
    if sum(item["actual"] for item in groups.values()) != totals["actual"]:
        raise ValueError("broken-ref-review 模式实际错误合计与 57 不相符")
    if sum(item["latent"] for item in groups.values()) != totals["latent"]:
        raise ValueError("broken-ref-review 模式潜在错误合计与 20 不相符")
    for pattern_id, expected in PATTERN_COUNTS.items():
        item = groups[pattern_id]
        if (item["count"], item["actual"], item["latent"]) != expected:
            raise ValueError(f"broken-ref-review 模式 {pattern_id} 计数与登记不一致")

    templates = int(match.group(1))
    locations = int(match.group(2))
    if templates != 34 or locations != 77:
        raise ValueError("broken-ref-review 模板/位置总数不是 34/77")
    if totals["actual"] + totals["latent"] != locations:
        raise ValueError("broken-ref-review 实际+潜在与 77 不相符")
    if totals["latent_if"] + totals["latent_sumif"] != totals["latent"]:
        raise ValueError("broken-ref-review B-IF/B-SUMIF 合计与 20 不相符")
    return {
        "templates": templates,
        "locations": locations,
        "actual": totals["actual"],
        "latent": totals["latent"],
        "formulaRefTokens": int(tokens_match.group(1)),
        "patternGroups": {key: dict(value) for key, value in groups.items()},
    }


def _acceptance_index(acceptance):
    templates = acceptance.get("templates")
    if not isinstance(templates, dict):
        raise ValueError("subject_acceptance.json 缺少 templates")
    by_tid = {}
    for key, record in templates.items():
        if not isinstance(key, str) or len(key) != 64:
            raise ValueError("subject_acceptance.json 模板键格式错误")
        tid = record.get("templateId")
        if not isinstance(tid, str) or re.fullmatch(r"[0-9a-f]{12}", tid) is None:
            raise ValueError("subject_acceptance.json 缺少 templateId")
        if tid in by_tid:
            raise ValueError(f"subject_acceptance.json templateId 重复：{tid}")
        by_tid[tid] = (key, record)
    return by_tid


def _validate_template(meta, by_tid, layouts, label):
    if not isinstance(meta, dict):
        raise ValueError(f"{label} 的模板对象格式错误")
    for key in ("templateId", "code", "name"):
        if not isinstance(meta.get(key), str) or not meta[key]:
            raise ValueError(f"{label} 缺少模板 {key}")
    tid = meta["templateId"]
    if tid not in by_tid:
        raise ValueError(f"{label} 的 templateId 不在 subject_acceptance.json：{tid}")
    full_key, record = by_tid[tid]
    if record.get("code") != meta["code"] or record.get("name") != meta["name"]:
        raise ValueError(f"{label} 的模板名称/代码与 subject_acceptance.json 不一致：{tid}")
    layout = layouts.get(full_key)
    if not isinstance(layout, dict):
        raise ValueError(f"{label} 的 templateId 不在 subject_layouts.json：{tid}")
    if layout.get("code") != meta["code"] or layout.get("name") != meta["name"]:
        raise ValueError(f"{label} 的模板名称/代码与 subject_layouts.json 不一致：{tid}")


def _walk_template_metas(value):
    if isinstance(value, dict):
        if "templateId" in value:
            yield value
        for item in value.values():
            yield from _walk_template_metas(item)
    elif isinstance(value, list):
        for item in value:
            yield from _walk_template_metas(item)


def _blank_error_index(blank_errors):
    index = {}
    for sha, mapping in blank_errors.items():
        if not isinstance(sha, str) or len(sha) != 64:
            raise ValueError("blank_errors.json 模板键格式错误")
        tid = sha[:12]
        if tid in index:
            raise ValueError(f"blank_errors.json templateId 前缀冲突：{tid}")
        index[tid] = mapping if isinstance(mapping, dict) else {}
    return index


def _validate_no_absolute_path(value, label):
    text = value if isinstance(value, str) else json.dumps(value, ensure_ascii=False)
    match = ABS_PATH_RE.search(text)
    if match:
        raise ValueError(f"{label} 含本地绝对路径：{match.group(0)}")


def _check_sum_range(finding, label):
    if not isinstance(finding, dict):
        raise ValueError(f"{label} 的求和截断记录格式错误")
    location = finding.get("location")
    sum_range = finding.get("sumRange")
    missed_rows = finding.get("missedRows")
    if not isinstance(location, str) or "!" not in location:
        raise ValueError(f"{label} 缺少有效位置")
    sheet, cell = location.rsplit("!", 1)
    if finding.get("sheet") != sheet or finding.get("cell") != cell:
        raise ValueError(f"{label} 的位置字段不一致：{location}")
    if not isinstance(sum_range, str):
        raise ValueError(f"{label} 缺少 sumRange")
    match = re.fullmatch(r"[A-Z]+(\d+):[A-Z]+(\d+)", sum_range)
    if not match:
        raise ValueError(f"{label} 的 sumRange 格式错误：{sum_range}")
    low, high = int(match.group(1)), int(match.group(2))
    if low > high:
        raise ValueError(f"{label} 的 sumRange 起止行倒置：{sum_range}")
    if not isinstance(missed_rows, list) or not missed_rows:
        raise ValueError(f"{label} 缺少 missedRows")
    if any(type(row) is not int for row in missed_rows):
        raise ValueError(f"{label} 的 missedRows 必须是整数")
    if any(low <= row <= high for row in missed_rows):
        raise ValueError(f"{label} 的 missedRows 落在当前 sumRange 内：{sum_range}")


def _sum_range_key(finding):
    """Dedupe/sort key for sum-range findings.

    One cell can legitimately carry two different SUM ranges (for example
    ``调整分录汇总!F10`` with ``F13:F34`` and ``G13:G34``), so the key must
    include ``sumRange``; using ``location`` alone would drop a real finding.
    """

    return (finding["location"], finding["sumRange"])


def validate_evidence(evidence, review, blank_errors, acceptance, layouts):
    """Cross-check every fact the repair pack relies on and return the evidence."""

    if not isinstance(evidence, dict) or evidence.get("schemaVersion") != 1:
        raise ValueError("缺陷证据 schemaVersion 必须为 1")
    for key in (
        "brokenRefPatterns",
        "vlookupOutOfBounds",
        "sumRangeTruncated",
        "xllDownstreamNotes",
        "forensicDiagnoses",
    ):
        if not isinstance(evidence.get(key), dict):
            raise ValueError(f"缺陷证据缺少 {key}")
    _validate_no_absolute_path(evidence, "缺陷证据")

    by_tid = _acceptance_index(acceptance)
    error_index = _blank_error_index(blank_errors)
    for meta in _walk_template_metas(evidence):
        _validate_template(meta, by_tid, layouts, "缺陷证据")

    # ---- broken-reference shared patterns ----
    broken = evidence["brokenRefPatterns"]
    patterns = broken.get("patterns")
    if not isinstance(patterns, list) or [item.get("id") for item in patterns] != list(PATTERN_ORDER):
        raise ValueError("brokenRefPatterns 模式顺序或数量不符合约定")
    all_cells = []
    seen_locations = set()
    for pattern in patterns:
        expected = PATTERN_COUNTS[pattern["id"]]
        cells = pattern.get("cells")
        if not isinstance(cells, list) or not cells:
            raise ValueError(f"模式 {pattern['id']} 缺少 cells")
        if pattern.get("count") != len(cells):
            raise ValueError(f"模式 {pattern['id']} 的 count 与 cells 不一致")
        actual = sum(1 for cell in cells if cell.get("classification") == "actual")
        latent = sum(1 for cell in cells if cell.get("classification") == "latent")
        if actual + latent != len(cells):
            raise ValueError(f"模式 {pattern['id']} 含未知分类")
        if (pattern.get("actual"), pattern.get("latent")) != (actual, latent):
            raise ValueError(f"模式 {pattern['id']} 的实际/潜在计数不一致")
        if (len(cells), actual, latent) != expected:
            raise ValueError(f"模式 {pattern['id']} 未闭合到约定计数")
        for cell in cells:
            if not isinstance(cell, dict):
                raise ValueError(f"模式 {pattern['id']} 的 cell 记录格式错误")
            key = cell.get("location")
            unique_key = (cell.get("templateId"), key)
            if unique_key in seen_locations:
                raise ValueError(f"brokenRefPatterns 位置重复：{key}")
            seen_locations.add(unique_key)
            if cell.get("location") != f"{cell.get('sheet')}!{cell.get('cell')}":
                raise ValueError(f"位置字段不一致：{key}")
            if "#REF!" not in str(cell.get("formula", "")):
                raise ValueError(f"坏引用公式缺少 #REF!：{key}")
            observed = error_index.get(cell.get("templateId"), {}).get(key)
            if cell.get("classification") == "actual" and observed != "#REF!":
                raise ValueError(f"实际 #REF! 未在 blank_errors.json 复现：{key}")
            if cell.get("classification") == "latent" and observed == "#REF!":
                raise ValueError(f"潜在坏引用在 blank_errors.json 被复现为 #REF!：{key}")
            all_cells.append(cell)

    summary = broken.get("summary")
    derived_summary = {
        "templates": len({cell["templateId"] for cell in all_cells}),
        "locations": len(all_cells),
        "actual": sum(1 for cell in all_cells if cell["classification"] == "actual"),
        "latent": sum(1 for cell in all_cells if cell["classification"] == "latent"),
        "formulaRefTokens": review["formulaRefTokens"],
    }
    if summary != derived_summary:
        raise ValueError("brokenRefPatterns 汇总与 cells 不一致")
    if derived_summary["templates"] != review["templates"] or derived_summary["locations"] != review["locations"]:
        raise ValueError("brokenRefPatterns 未与 broken-ref-review 的 34/77 闭合")
    if (derived_summary["actual"], derived_summary["latent"]) != (review["actual"], review["latent"]):
        raise ValueError("brokenRefPatterns 未与 broken-ref-review 的 57/20 闭合")
    for pattern in patterns:
        expected = review["patternGroups"][pattern["id"]]
        if (pattern["count"], pattern["actual"], pattern["latent"]) != (
            expected["count"],
            expected["actual"],
            expected["latent"],
        ):
            raise ValueError(f"模式 {pattern['id']} 与 broken-ref-review 的聚类计数不一致")

    template_map = defaultdict(list)
    for cell in all_cells:
        template_map[cell["templateId"]].append(cell)
    listed_templates = broken.get("templates")
    if not isinstance(listed_templates, list) or len(listed_templates) != len(template_map):
        raise ValueError("brokenRefPatterns 模板列表与 cells 不一致")
    listed_ids = set()
    for item in listed_templates:
        tid = item.get("templateId")
        if tid in listed_ids:
            raise ValueError(f"brokenRefPatterns 模板重复：{tid}")
        listed_ids.add(tid)
        cells = template_map.get(tid, [])
        if not cells:
            raise ValueError(f"brokenRefPatterns 模板 {tid} 没有对应 cells")
        if item.get("count") != len(cells):
            raise ValueError(f"brokenRefPatterns 模板 {tid} 的 count 不一致")
        actual = sum(1 for cell in cells if cell["classification"] == "actual")
        latent = len(cells) - actual
        if (item.get("actual"), item.get("latent")) != (actual, latent):
            raise ValueError(f"brokenRefPatterns 模板 {tid} 的实际/潜在计数不一致")
        expected_locations = [
            cell["location"]
            for cell in sorted(
                cells, key=lambda cell: (_natural_key(cell["sheet"]), _natural_key(cell["cell"]))
            )
        ]
        if item.get("locations") != expected_locations:
            raise ValueError(f"brokenRefPatterns 模板 {tid} 的位置清单不一致")
    if listed_ids != set(template_map):
        raise ValueError("brokenRefPatterns 模板列表与 cells 的 templateId 集合不一致")

    # ---- VLOOKUP out-of-bounds ----
    vlookup = evidence["vlookupOutOfBounds"]
    vlookup_templates = vlookup.get("templates")
    if not isinstance(vlookup_templates, list) or len(vlookup_templates) != 3:
        raise ValueError("vlookupOutOfBounds 必须包含 3 份模板")
    vlookup_total = 0
    vlookup_codes = {}
    for item in vlookup_templates:
        code = item.get("code")
        cells = item.get("cells")
        if code not in VLOOKUP_COUNTS or code in vlookup_codes:
            raise ValueError(f"vlookupOutOfBounds 模板代码异常：{code}")
        if not isinstance(cells, list) or len(cells) != VLOOKUP_COUNTS[code]:
            raise ValueError(f"vlookupOutOfBounds 模板 {code} 格数不一致")
        if item.get("count") != len(cells):
            raise ValueError(f"vlookupOutOfBounds 模板 {code} 的 count 不一致")
        if item.get("locations") != [cell.get("location") for cell in cells]:
            raise ValueError(f"vlookupOutOfBounds 模板 {code} 的位置清单不一致")
        if item.get("tableArrayColumns") != 1 or item.get("colIndexNum") != 2:
            raise ValueError(f"vlookupOutOfBounds 模板 {code} 的列越界事实不一致")
        for cell in cells:
            location = cell.get("location")
            if location != f"{cell.get('sheet')}!{cell.get('cell')}":
                raise ValueError(f"vlookupOutOfBounds 位置字段不一致：{location}")
            if "VLOOKUP(" not in str(cell.get("formula", "")).upper():
                raise ValueError(f"vlookupOutOfBounds 公式不含 VLOOKUP：{location}")
            if error_index.get(item["templateId"], {}).get(location) != "#REF!":
                raise ValueError(f"VLOOKUP 越界位置未在 blank_errors.json 报 #REF!：{location}")
        vlookup_codes[code] = len(cells)
        vlookup_total += len(cells)
    if vlookup_codes != VLOOKUP_COUNTS:
        raise ValueError("vlookupOutOfBounds 模板计数与 14/5/7 不一致")
    if vlookup.get("summary") != {"templates": 3, "locations": vlookup_total} or vlookup_total != 26:
        raise ValueError("vlookupOutOfBounds 汇总与 3 份/26 格不一致")

    # ---- sum-range truncation ----
    sum_range = evidence["sumRangeTruncated"]
    live = sum_range.get("liveTemplates")
    historical = sum_range.get("historicalKnown")
    if not isinstance(live, list) or len(live) != 11:
        raise ValueError("sumRangeTruncated 必须包含 11 份 R12–R13 实测模板")
    if not isinstance(historical, list) or len(historical) != 1:
        raise ValueError("sumRangeTruncated 必须包含 1 份 HN 历史备注")
    live_codes = {}
    live_findings = 0
    for item in live:
        code = item.get("code")
        if code not in SUM_RANGE_LIVE_COUNTS or code in live_codes:
            raise ValueError(f"sumRangeTruncated 模板代码异常：{code}")
        findings = item.get("findings")
        if not isinstance(findings, list) or len(findings) != SUM_RANGE_LIVE_COUNTS[code]:
            raise ValueError(f"sumRangeTruncated 模板 {code} 的处数不一致")
        if item.get("count") != len(findings):
            raise ValueError(f"sumRangeTruncated 模板 {code} 的 count 不一致")
        for finding in findings:
            _check_sum_range(finding, f"sumRangeTruncated {code}")
        keys = [_sum_range_key(finding) for finding in findings]
        if len(keys) != len(set(keys)):
            raise ValueError(f"sumRangeTruncated 模板 {code} 的 (location, sumRange) 重复")
        live_codes[code] = len(findings)
        live_findings += len(findings)
    if live_codes != SUM_RANGE_LIVE_COUNTS or live_findings != 62:
        raise ValueError("sumRangeTruncated 实测批次未闭合到 11 份/62 处")
    historical_findings = 0
    for item in historical:
        code = item.get("code")
        if code not in SUM_RANGE_HISTORICAL_COUNTS:
            raise ValueError(f"sumRangeTruncated 历史备注代码异常：{code}")
        findings = item.get("findings")
        if not isinstance(findings, list) or len(findings) != SUM_RANGE_HISTORICAL_COUNTS[code]:
            raise ValueError("sumRangeTruncated 历史备注处数不一致")
        if item.get("count") != len(findings):
            raise ValueError("sumRangeTruncated 历史备注 count 不一致")
        for finding in findings:
            _check_sum_range(finding, f"sumRangeTruncated historical {code}")
        keys = [_sum_range_key(finding) for finding in findings]
        if len(keys) != len(set(keys)):
            raise ValueError(f"sumRangeTruncated 历史备注 {code} 的 (location, sumRange) 重复")
        historical_findings += len(findings)
    if historical_findings != 2:
        raise ValueError("sumRangeTruncated 历史备注未闭合到 HN 2 处")
    if sum_range.get("summary") != {
        "liveTemplates": len(live),
        "liveFindings": live_findings,
        "historicalTemplates": len(historical),
        "historicalFindings": historical_findings,
    }:
        raise ValueError("sumRangeTruncated 汇总与明细不一致")

    # ---- external-function downstream notes ----
    xll = evidence["xllDownstreamNotes"]
    notes = xll.get("notes")
    if not isinstance(notes, list) or len(notes) != 1:
        raise ValueError("xllDownstreamNotes 必须包含 1 条 HJ 备注")
    note = notes[0]
    if note.get("code") != "HJ" or note.get("upstreamFunction") != "_xll.cw_mapdesc":
        raise ValueError("xllDownstreamNotes 的 HJ/_xll.cw_mapdesc 事实不一致")
    lookup_cells = note.get("lookupCells")
    upstream_cells = note.get("upstreamCells")
    derived_cells = note.get("derivedCells")
    if not all(isinstance(value, list) for value in (lookup_cells, upstream_cells, derived_cells)):
        raise ValueError("xllDownstreamNotes 缺少 cells 明细")
    if (len(lookup_cells), len(upstream_cells), len(derived_cells)) != (5, 10, 10):
        raise ValueError("xllDownstreamNotes 的 5/10/10 格数不一致")
    if note.get("lookupLocations") != [cell.get("location") for cell in lookup_cells]:
        raise ValueError("xllDownstreamNotes 的 lookupLocations 不一致")
    if note.get("upstreamLocations") != [cell.get("location") for cell in upstream_cells]:
        raise ValueError("xllDownstreamNotes 的 upstreamLocations 不一致")
    if note.get("derivedLocations") != [cell.get("location") for cell in derived_cells]:
        raise ValueError("xllDownstreamNotes 的 derivedLocations 不一致")
    tid = note.get("templateId")
    for cell in lookup_cells:
        location = cell.get("location")
        if error_index.get(tid, {}).get(location) != "#N/A":
            raise ValueError(f"HJ 下游查找未在 blank_errors.json 报 #N/A：{location}")
    for cell in upstream_cells:
        location = cell.get("location")
        if "_xll.cw_mapdesc" not in str(cell.get("formula", "")):
            raise ValueError(f"HJ 上游公式不含 _xll.cw_mapdesc：{location}")
        if error_index.get(tid, {}).get(location) != "#NAME?":
            raise ValueError(f"HJ 上游外接函数未报 #NAME?：{location}")
    for cell in derived_cells:
        location = cell.get("location")
        if "RIGHT(" not in str(cell.get("formula", "")).upper():
            raise ValueError(f"HJ 派生列公式不含 RIGHT：{location}")
        if error_index.get(tid, {}).get(location) != "#NAME?":
            raise ValueError(f"HJ 派生列未报 #NAME?：{location}")
    if xll.get("summary") != {
        "templates": 1,
        "lookupLocations": 5,
        "upstreamLocations": 10,
        "derivedLocations": 10,
    }:
        raise ValueError("xllDownstreamNotes 汇总与明细不一致")

    # ---- forensic root-cause diagnoses ----
    forensic = evidence["forensicDiagnoses"]
    clusters = forensic.get("clusters")
    if (
        not isinstance(clusters, list)
        or any(not isinstance(cluster, dict) for cluster in clusters)
        or [cluster.get("id") for cluster in clusters] != list(FORENSIC_CLUSTER_ORDER)
    ):
        raise ValueError("forensicDiagnoses 聚类顺序或数量不符合约定")
    clusters_by_id = {cluster["id"]: cluster for cluster in clusters}
    pattern_cells = {pattern["id"]: pattern["cells"] for pattern in patterns}
    broken_by_tid = {item["templateId"]: item for item in listed_templates}
    for cluster in clusters:
        label = f"forensicDiagnoses 聚类 {cluster['id']}"
        for field in ("title", "scope", "description", "rootCause", "action"):
            if not isinstance(cluster.get(field), str) or not cluster[field].strip():
                raise ValueError(f"{label} 缺少 {field}")
        templates = cluster.get("templates")
        if not isinstance(templates, list) or not templates:
            raise ValueError(f"{label} 缺少 templates")
        expected_count, expected_locations = FORENSIC_CLUSTER_COUNTS[cluster["id"]]
        if (cluster.get("count"), cluster.get("locationCount"), len(templates)) != (
            expected_count,
            expected_locations,
            expected_count,
        ):
            raise ValueError(
                f"{label} 的数量未闭合到 {expected_count} 份 / {expected_locations} 处"
            )
        ids = [entry.get("templateId") for entry in templates]
        if len(ids) != len(set(ids)):
            raise ValueError(f"{label} 的模板重复")

    # c28 merged slave-cell ghost formula: set, location and intact visible D28.
    c28 = clusters_by_id["c28-merged-slave-ghost"]
    c28_cells = {cell["templateId"]: cell for cell in pattern_cells["alternative-key-test-c28"]}
    if len(c28_cells) != 7 or not C28_VISIBLE_MERGED_TEMPLATES <= set(c28_cells):
        raise ValueError("alternative-key-test-c28 的 7 份模板与 C28 合并从属格事实不闭合")
    c28_entries = {}
    for entry in c28["templates"]:
        if not isinstance(entry, dict):
            raise ValueError("c28-merged-slave-ghost 的模板记录格式错误")
        tid = entry.get("templateId")
        if tid in c28_entries:
            raise ValueError(f"c28-merged-slave-ghost 模板重复：{tid}")
        c28_entries[tid] = entry
    if set(c28_entries) != set(c28_cells):
        raise ValueError("c28-merged-slave-ghost 的模板清单与 alternative-key-test-c28 不一致")
    for tid, entry in c28_entries.items():
        cell = c28_cells[tid]
        label = f"c28-merged-slave-ghost 模板 {tid}"
        if (entry.get("code"), entry.get("name"), entry.get("sheet"), entry.get("location")) != (
            cell["code"],
            cell["name"],
            cell["sheet"],
            cell["location"],
        ):
            raise ValueError(f"{label} 的工作表/位置与坏引用登记不一致")
        if (
            cell.get("cell") != C28_GHOST_CELL
            or cell.get("formula") != C28_GHOST_FORMULA
            or cell.get("classification") != "actual"
        ):
            raise ValueError(f"{label} 未登记为实际 C28 幽灵公式")
        merged_visible = tid in C28_VISIBLE_MERGED_TEMPLATES
        expected_fields = {
            "mergedRange": C28_MERGED_RANGE,
            "masterCell": C28_MASTER_CELL,
            "masterLabel": C28_MASTER_LABEL,
            "ghostCell": C28_GHOST_CELL,
            "ghostFormula": C28_GHOST_FORMULA,
            "intactVisibleCell": C28_VISIBLE_CELL,
            "intactVisibleFormula": (
                C28_VISIBLE_FORMULA_WITH_MERGE if merged_visible else C28_VISIBLE_FORMULA
            ),
            "intactMergedRange": C28_VISIBLE_MERGED_RANGE if merged_visible else None,
        }
        for field, expected in expected_fields.items():
            if entry.get(field) != expected:
                raise ValueError(f"{label} 的 {field} 事实不一致")

    # d38 confirmation index labels: the 19 broken templates and healthy siblings.
    d38 = clusters_by_id["d38-confirmation-index-label"]
    d38_cells = {cell["templateId"]: cell for cell in pattern_cells["confirmation-control-d38"]}
    if len(d38_cells) != 19:
        raise ValueError("confirmation-control-d38 必须为 19 份模板")
    d38_entries = {}
    for entry in d38["templates"]:
        if not isinstance(entry, dict):
            raise ValueError("d38-confirmation-index-label 的模板记录格式错误")
        tid = entry.get("templateId")
        if tid in d38_entries:
            raise ValueError(f"d38-confirmation-index-label 模板重复：{tid}")
        d38_entries[tid] = entry
    if set(d38_entries) != set(d38_cells):
        raise ValueError("d38-confirmation-index-label 的模板清单与 confirmation-control-d38 不一致")
    for tid, entry in d38_entries.items():
        cell = d38_cells[tid]
        label = f"d38-confirmation-index-label 模板 {tid}"
        if (
            entry.get("code"),
            entry.get("name"),
            entry.get("sheet"),
            entry.get("cell"),
            entry.get("location"),
            entry.get("formula"),
            entry.get("classification"),
        ) != (
            cell["code"],
            cell["name"],
            D38_SHEET,
            D38_CELL,
            f"{D38_SHEET}!{D38_CELL}",
            D38_FORMULA,
            cell["classification"],
        ):
            raise ValueError(f"{label} 的位置/公式与坏引用登记不一致")
    healthy = d38.get("healthySiblingExamples")
    if not isinstance(healthy, list) or len(healthy) != len(D38_HEALTHY_EXAMPLES):
        raise ValueError("D38 健康同系模板必须覆盖 EA 新 / EC 新 / ED 新 3 份")
    healthy_ids = set()
    for example in healthy:
        if not isinstance(example, dict):
            raise ValueError("D38 健康同系模板记录格式错误")
        tid = example.get("templateId")
        expected = D38_HEALTHY_EXAMPLES.get(tid)
        if expected is None or tid in healthy_ids:
            raise ValueError(f"D38 健康同系模板 templateId 异常：{tid}")
        healthy_ids.add(tid)
        code, name, index_value = expected
        if (example.get("code"), example.get("name")) != (code, name):
            raise ValueError(f"D38 健康同系模板名称/代码不一致：{tid}")
        if (example.get("sheet"), example.get("cell"), example.get("location")) != (
            D38_SHEET,
            D38_CELL,
            f"{D38_SHEET}!{D38_CELL}",
        ):
            raise ValueError(f"D38 健康同系模板位置不一致：{tid}")
        if (
            example.get("indexValue"),
            example.get("indexKind"),
            example.get("directorySheet"),
            example.get("directoryEntry"),
        ) != (index_value, "纯文本索引号", "目录", "发函情况表"):
            raise ValueError(f"D38 健康同系模板索引事实不一致：{tid}")
        if not isinstance(example.get("fact"), str) or not example["fact"].strip():
            raise ValueError(f"D38 健康同系模板缺少 fact：{tid}")
        if tid in d38_cells:
            raise ValueError(f"D38 健康同系模板落在断链集合内：{tid}")
        if error_index.get(tid, {}).get(f"{D38_SHEET}!{D38_CELL}") == "#REF!":
            raise ValueError(f"D38 健康同系模板在 blank_errors.json 报 #REF!：{tid}")
    if healthy_ids != set(D38_HEALTHY_EXAMPLES):
        raise ValueError("D38 健康同系模板未覆盖 EA 新 / EC 新 / ED 新")

    # EB/KI custody index labels: single-point directory-index-other templates.
    ebki = clusters_by_id["eb-ki-custody-index-label"]
    if ebki.get("procedureText") != EB_KI_PROCEDURE_TEXT:
        raise ValueError("eb-ki-custody-index-label 的程序条文不一致")
    directory_cells = defaultdict(list)
    for cell in pattern_cells["directory-index-other"]:
        directory_cells[cell["templateId"]].append(cell)
    ebki_entries = {}
    for entry in ebki["templates"]:
        if not isinstance(entry, dict):
            raise ValueError("eb-ki-custody-index-label 的模板记录格式错误")
        tid = entry.get("templateId")
        if tid in ebki_entries:
            raise ValueError(f"eb-ki-custody-index-label 模板重复：{tid}")
        ebki_entries[tid] = entry
    if set(ebki_entries) != set(EB_KI_TEMPLATES):
        raise ValueError("eb-ki-custody-index-label 的模板清单不是 EB 新 / EB 旧 / KI")
    for tid, expected in EB_KI_TEMPLATES.items():
        entry = ebki_entries[tid]
        label = f"eb-ki-custody-index-label 模板 {tid}"
        matches = directory_cells.get(tid, [])
        if len(matches) != 1:
            raise ValueError(f"{label} 不属于 directory-index-other 的唯一单点位置")
        cell = matches[0]
        if (
            cell.get("sheet") != "可供参考程序表"
            or cell.get("cell") != expected["cell"]
            or cell.get("formula") != D38_FORMULA
        ):
            raise ValueError(f"{label} 与 directory-index-other 的目标位置/公式不一致")
        if len(template_map.get(tid, [])) != 1 or broken_by_tid.get(tid, {}).get("count") != 1:
            raise ValueError(f"{label} 不是 count == 1 的单点 #REF! 模板")
        if (
            entry.get("code"),
            entry.get("name"),
            entry.get("sheet"),
            entry.get("cell"),
            entry.get("location"),
            entry.get("formula"),
        ) != (
            expected["code"],
            expected["name"],
            "可供参考程序表",
            expected["cell"],
            f"可供参考程序表!{expected['cell']}",
            D38_FORMULA,
        ):
            raise ValueError(f"{label} 的位置/公式事实不一致")
        if (
            entry.get("indexKind"),
            entry.get("lowerPlainTextIndex"),
        ) != ("非数值索引号栏", EB_KI_LOWER_PLAIN_TEXT_INDEX):
            raise ValueError(f"{label} 的索引号栏事实不一致")
        for field in ("upperIndexRange", "upperIndexFormula", "upperIndexTarget"):
            if entry.get(field) != expected[field]:
                raise ValueError(f"{label} 的 {field} 事实不一致")

    # VLOOKUP deleted mapping column: three templates, 26 cells, HJ healthy sibling.
    vlookup_diag = clusters_by_id["vlookup-deleted-mapping-col"]
    vlookup_by_tid = {item["templateId"]: item for item in vlookup_templates}
    vlookup_entries = {}
    for entry in vlookup_diag["templates"]:
        if not isinstance(entry, dict):
            raise ValueError("vlookup-deleted-mapping-col 的模板记录格式错误")
        tid = entry.get("templateId")
        if tid in vlookup_entries:
            raise ValueError(f"vlookup-deleted-mapping-col 模板重复：{tid}")
        vlookup_entries[tid] = entry
    if set(vlookup_entries) != set(vlookup_by_tid):
        raise ValueError("vlookup-deleted-mapping-col 的模板清单与 vlookupOutOfBounds 不一致")
    for tid, entry in vlookup_entries.items():
        item = vlookup_by_tid[tid]
        label = f"vlookup-deleted-mapping-col 模板 {tid}"
        if (
            entry.get("code"),
            entry.get("name"),
            entry.get("sheet"),
            entry.get("tableArray"),
            entry.get("tableArrayColumns"),
            entry.get("colIndexNum"),
        ) != (
            item["code"],
            item["name"],
            item["sheet"],
            item["tableArray"],
            item["tableArrayColumns"],
            item["colIndexNum"],
        ):
            raise ValueError(f"{label} 的列越界事实与 vlookupOutOfBounds 不一致")
        if (
            entry.get("count"),
            entry.get("locations"),
            entry.get("formulaPattern"),
        ) != (item["count"], item["locations"], item["formulaPattern"]):
            raise ValueError(f"{label} 的格数/位置/公式模式与 vlookupOutOfBounds 不一致")
        if entry.get("count") != VLOOKUP_COUNTS[item["code"]]:
            raise ValueError(f"{label} 的格数与 14/5/7 登记不一致")
        if not isinstance(entry.get("issue"), str) or not entry["issue"].strip():
            raise ValueError(f"{label} 缺少 issue")
    vlookup_healthy = vlookup_diag.get("healthySiblingExamples")
    if not isinstance(vlookup_healthy, list) or len(vlookup_healthy) != 1:
        raise ValueError("vlookup-deleted-mapping-col 必须包含 1 份 HJ 健康对照")
    example = vlookup_healthy[0]
    if not isinstance(example, dict):
        raise ValueError("vlookup-deleted-mapping-col 的健康对照格式错误")
    for field, expected in VLOOKUP_HEALTHY_EXAMPLE.items():
        if example.get(field) != expected:
            raise ValueError(f"VLOOKUP 健康对照的 {field} 事实不一致")
    if not isinstance(example.get("fact"), str) or not example["fact"].strip():
        raise ValueError("VLOOKUP 健康对照缺少 fact")
    hj_tid = VLOOKUP_HEALTHY_EXAMPLE["templateId"]
    if hj_tid in vlookup_by_tid or hj_tid in template_map:
        raise ValueError("VLOOKUP 健康对照 HJ 落在断链集合内")
    if error_index.get(hj_tid, {}).get("审定表!A6") == "#REF!":
        raise ValueError("VLOOKUP 健康对照 HJ 在 blank_errors.json 出现 #REF!")
    if note.get("templateId") != hj_tid:
        raise ValueError("VLOOKUP 健康对照 HJ 与 xllDownstreamNotes 的模板不一致")
    table_match = re.search(
        r"\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+", str(note.get("lookupFormulaPattern", ""))
    )
    if not table_match or table_match.group(0) != example["tableArray"]:
        raise ValueError("VLOOKUP 健康对照 HJ 的 table_array 与 xllDownstreamNotes 不一致")

    forensic_ids = set()
    forensic_entries = 0
    for cluster in clusters:
        forensic_entries += len(cluster["templates"])
        forensic_ids.update(entry["templateId"] for entry in cluster["templates"])
    if forensic.get("summary") != {
        "clusters": 4,
        "templates": len(forensic_ids),
        "templateEntries": forensic_entries,
    }:
        raise ValueError("forensicDiagnoses 汇总与 4 个聚类明细不一致")
    if len(forensic_ids) != 28 or forensic_entries != 32:
        raise ValueError("forensicDiagnoses 未闭合到 4 类 / 28 份去重模板 / 32 条记录")

    return evidence


def build_model(
    evidence_path: Path = EVIDENCE_PATH,
    review_path: Path = BROKEN_REF_REVIEW_PATH,
    blank_errors_path: Path = BLANK_ERRORS_PATH,
    acceptance_path: Path = ACCEPTANCE_PATH,
    layouts_path: Path = LAYOUTS_PATH,
):
    evidence = _read_json(evidence_path)
    review = parse_broken_ref_review(_read_text(review_path))
    blank_errors = _read_json(blank_errors_path)
    acceptance = _read_json(acceptance_path)
    layouts = _read_json(layouts_path)
    return validate_evidence(evidence, review, blank_errors, acceptance, layouts)


def _cell(value) -> str:
    return str(value).replace("\r", " ").replace("\n", " ").replace("|", "\\|")


def _row(*cells) -> str:
    return "| " + " | ".join(_cell(value) for value in cells) + " |"


def _group_cells_by_template(cells):
    grouped = defaultdict(list)
    for cell in cells:
        grouped[cell["templateId"]].append(cell)
    items = list(grouped.items())
    items.sort(key=lambda pair: (pair[1][0]["code"], pair[1][0]["name"], _natural_key(pair[0])))
    return items


def single_point_high_leverage_groups(evidence):
    """Group every count == 1 brokenRefPatterns template by forensic cluster.

    The three broken-reference forensic clusters come first; any single-point
    template outside them stays grouped under its original shared pattern so
    the list always covers every count == 1 template exactly once.
    """

    broken = evidence["brokenRefPatterns"]
    patterns = {pattern["id"]: pattern for pattern in broken["patterns"]}
    pattern_order = {
        pattern["id"]: index for index, pattern in enumerate(broken["patterns"])
    }
    forensic = evidence["forensicDiagnoses"]
    cluster_by_id = {cluster["id"]: cluster for cluster in forensic["clusters"]}
    cluster_of_template = {}
    for cluster_id in SINGLE_POINT_CLUSTER_IDS:
        for entry in cluster_by_id[cluster_id]["templates"]:
            cluster_of_template[entry["templateId"]] = cluster_id

    cell_by_template = defaultdict(list)
    for pattern in broken["patterns"]:
        for cell in pattern["cells"]:
            cell_by_template[cell["templateId"]].append((pattern["id"], cell))

    cluster_entries = {cluster_id: [] for cluster_id in SINGLE_POINT_CLUSTER_IDS}
    other_entries = defaultdict(list)
    for item in broken["templates"]:
        if item["count"] != 1:
            continue
        tid = item["templateId"]
        candidates = cell_by_template.get(tid, [])
        if len(candidates) != 1:
            raise ValueError(f"单点 #REF! 模板 {tid} 的 cells 数量不是 1")
        pattern_id, cell = candidates[0]
        entry = {
            "templateId": tid,
            "code": item["code"],
            "name": item["name"],
            "location": cell["location"],
            "patternId": pattern_id,
            "patternLabel": patterns[pattern_id]["label"],
        }
        cluster_id = cluster_of_template.get(tid)
        if cluster_id in cluster_entries:
            cluster_entries[cluster_id].append(entry)
        else:
            other_entries[pattern_id].append(entry)

    def sorted_entries(entries):
        return sorted(
            entries, key=lambda entry: (entry["code"], entry["name"], entry["templateId"])
        )

    groups = []
    for cluster_id in SINGLE_POINT_CLUSTER_IDS:
        entries = sorted_entries(cluster_entries[cluster_id])
        if entries:
            groups.append(
                {
                    "id": cluster_id,
                    "label": f"{cluster_by_id[cluster_id]['title']}（`{cluster_id}`）",
                    "templates": entries,
                }
            )
    for pattern_id in sorted(other_entries, key=lambda pid: pattern_order[pid]):
        groups.append(
            {
                "id": pattern_id,
                "label": (
                    f"其他单点（{patterns[pattern_id]['label']}，`{pattern_id}`）"
                ),
                "templates": sorted_entries(other_entries[pattern_id]),
            }
        )
    return groups


def render_document(evidence) -> str:
    broken = evidence["brokenRefPatterns"]
    vlookup = evidence["vlookupOutOfBounds"]
    sum_range = evidence["sumRangeTruncated"]
    xll = evidence["xllDownstreamNotes"]
    forensic = evidence["forensicDiagnoses"]

    lines = [
        "# 面向模板维护方的共享缺陷修订单",
        "",
        "> 本文件由 `scripts/render_maintainer_pack.py build` 从仓库内只读证据生成；请勿手工编辑。",
        "> 生成过程不读取原模板二进制、桌面 Excel 或仓库外临时文件，不含本地绝对路径与客户数据。",
        "",
        "## 一览",
        "",
        "| 类别 | 模板数 | 位置/格数 | 闭合口径 |",
        "| --- | ---: | ---: | --- |",
        _row(
            "公式级 `#REF!` 共享模式",
            broken["summary"]["templates"],
            broken["summary"]["locations"],
            f"{broken['summary']['actual']} 实际 + {broken['summary']['latent']} 潜在",
        ),
        _row(
            "VLOOKUP 列序号越界 `#REF!`",
            vlookup["summary"]["templates"],
            vlookup["summary"]["locations"],
            "FF 14 / HK 5 / HO 7",
        ),
        _row(
            "求和范围截断（R12–R13 实测）",
            sum_range["summary"]["liveTemplates"],
            sum_range["summary"]["liveFindings"],
            "FB / FG / HL / KK / HQ / EH 新 / EQ / EU / KJ / KF / EI3",
        ),
        _row(
            "求和范围截断（历史 HN 备注）",
            sum_range["summary"]["historicalTemplates"],
            sum_range["summary"]["historicalFindings"],
            "基本每股收益 C29 / D29，单独标明来源",
        ),
        _row(
            "`_xll` 下游 VLOOKUP `#N/A`",
            xll["summary"]["templates"],
            xll["summary"]["lookupLocations"],
            "上游 `_xll.cw_mapdesc` D38:D46,D49 → B38:B46,B49",
        ),
        "",
        "## 1. 公式级 `#REF!` 共享模式",
        "",
        "以下位置均为公式文本中的真实 `#REF!`；**实际**表示已在 `blank_errors.json` 的空白重算中复现，"
        "**潜在**表示当前分支未触发但公式已损坏，仍需从原模板修复。",
        "",
        "### 1.1 模式汇总",
        "",
        "| 模式 | 处数 | 实际 | 潜在 | 公式模式 | 维护方动作 |",
        "| --- | ---: | ---: | ---: | --- | --- |",
    ]
    for pattern in broken["patterns"]:
        formulas = "<br>".join(f"`{formula}`" for formula in pattern["formulaPatterns"])
        families = "；".join(pattern["formulaFamilies"])
        lines.append(
            _row(
                pattern["label"],
                pattern["count"],
                pattern["actual"],
                pattern["latent"],
                formulas + ("<br>" + families if families else ""),
                pattern["maintainerAction"],
            )
        )
    lines.append("")
    for index, pattern in enumerate(broken["patterns"], 1):
        lines.extend([
            f"### 1.{index + 1} {pattern['label']}",
            "",
            f"- 处数：{pattern['count']}（实际 {pattern['actual']} / 潜在 {pattern['latent']}）",
            f"- 维护方动作：{pattern['maintainerAction']}",
            "",
            "| 模板 | templateId | 位置（分类） |",
            "| --- | --- | --- |",
        ])
        for tid, cells in _group_cells_by_template(pattern["cells"]):
            locations = "、".join(
                f"`{cell['location']}`（{'实际' if cell['classification'] == 'actual' else '潜在'}）"
                for cell in cells
            )
            lines.append(_row(f"{cells[0]['code']} {cells[0]['name']}", tid, locations))
        lines.append("")

    lines.extend([
        "## 2. VLOOKUP 列序号越界 `#REF!`",
        "",
        "这 3 份模板的 `table_array` 只有 1 列，但 `col_index_num=2`；查找一旦命中即返回 `#REF!`。",
        "修复必须由维护方确认原意目标列，二选一：**扩表区**或**改列序号**。",
        "",
        "| 模板 | templateId | 工作表 | table_array | 列数 | col_index_num | 格数 |",
        "| --- | --- | --- | --- | ---: | ---: | ---: |",
    ])
    for item in vlookup["templates"]:
        lines.append(
            _row(
                f"{item['code']} {item['name']}",
                item["templateId"],
                item["sheet"],
                item["tableArray"],
                item["tableArrayColumns"],
                item["colIndexNum"],
                item["count"],
            )
        )
    lines.append("")
    for item in vlookup["templates"]:
        lines.extend([
            f"### {item['code']} {item['name']}（`{item['templateId']}`）",
            "",
            f"- 公式模式：`{item['formulaPattern']}`",
            f"- 位置（{item['count']}）：" + "、".join(f"`{loc}`" for loc in item["locations"]),
            f"- 问题：{item['issue']}",
            "- 修复二选一：",
        ])
        for number, option in enumerate(item["repairOptions"], 1):
            lines.append(f"  {number}. {option}")
        lines.append(f"- 维护方确认：{item['maintainerConfirmation']}")
        lines.append("")

    lines.extend([
        "## 3. 求和范围截断",
        "",
        "R12–R13 真实桌面 Excel 复核发现下列原模板 `SUM` 范围截断；修订单只记录事实，"
        "不得为通过而放宽或降低审核门禁。",
        "",
        f"### 3.1 R12–R13 实测批次（{sum_range['summary']['liveTemplates']} 份 / "
        f"{sum_range['summary']['liveFindings']} 处）",
        "",
        "| 代码 | 模板 | templateId | 证据批次 | passed | sumRanges | 处数 |",
        "| --- | --- | --- | --- | --- | --- | ---: |",
    ])
    for item in sum_range["liveTemplates"]:
        checks = item.get("checks") or {}
        lines.append(
            _row(
                item["code"],
                item["name"],
                item["templateId"],
                item["evidenceBatch"],
                item.get("passed"),
                checks.get("sumRanges"),
                item["count"],
            )
        )
    lines.append("")
    for item in sum_range["liveTemplates"]:
        lines.extend([
            f"#### {item['code']} {item['name']}（`{item['templateId']}`）",
            "",
            f"- 实证批次：`{item['evidenceBatch']}`",
            f"- 维护方动作：{item['maintainerAction']}",
            "",
            "| 位置 | 当前 sumRange | missedRows |",
            "| --- | --- | --- |",
        ])
        for finding in sorted(item["findings"], key=_sum_range_key):
            missed = "、".join(str(row) for row in finding["missedRows"])
            lines.append(_row(finding["location"], finding["sumRange"], missed))
        lines.append("")

    lines.extend([
        "### 3.2 历史已知 HN 备注（1 份 / 2 处，单独来源）",
        "",
        "| 代码 | 模板 | templateId | 证据批次 | sumRanges | 处数 |",
        "| --- | --- | --- | --- | --- | ---: |",
    ])
    for item in sum_range["historicalKnown"]:
        lines.append(
            _row(
                item["code"],
                item["name"],
                item["templateId"],
                item["evidenceBatch"],
                (item.get("checks") or {}).get("sumRanges"),
                item["count"],
            )
        )
    for item in sum_range["historicalKnown"]:
        lines.extend([
            "",
            f"- 来源说明：{item['note']}",
            f"- 维护方动作：{item['maintainerAction']}",
            "",
            "| 位置 | 当前 sumRange | missedRows |",
            "| --- | --- | --- |",
        ])
        for finding in sorted(item["findings"], key=_sum_range_key):
            missed = "、".join(str(row) for row in finding["missedRows"])
            lines.append(_row(finding["location"], finding["sumRange"], missed))
    lines.append("")

    lines.extend([
        "## 4. `_xll` 下游 VLOOKUP `#N/A` 说明",
        "",
        "| 模板 | templateId | 工作表 | 查找位置 | 格数 |",
        "| --- | --- | --- | --- | ---: |",
    ])
    for note in xll["notes"]:
        lines.append(
            _row(
                f"{note['code']} {note['name']}",
                note["templateId"],
                note["sheet"],
                "、".join(f"`{loc}`" for loc in note["lookupLocations"]),
                len(note["lookupCells"]),
            )
        )
    lines.append("")
    for note in xll["notes"]:
        lines.extend([
            f"### {note['code']} {note['name']}（`{note['templateId']}`）",
            "",
            f"- 下游查找公式模式：`{note['lookupFormulaPattern']}`",
            f"- 上游函数：`{note['upstreamFunction']}`（`{note['upstreamRange']}` → `{note['derivedRange']}`）",
            f"- 上游公式模式：`{note['upstreamFormulaPattern']}`",
            f"- 派生列公式模式：`{note['derivedFormulaPattern']}`",
            f"- 事实：{note['fact']}",
            f"- 维护方/事务所决策：{note['maintainerDecision']}",
            f"- 上游位置（{len(note['upstreamCells'])}）：" + "、".join(f"`{loc}`" for loc in note["upstreamLocations"]),
            f"- 派生位置（{len(note['derivedCells'])}）：" + "、".join(f"`{loc}`" for loc in note["derivedLocations"]),
            "",
        ])

    lines.extend([
        "## 5. 精确法医诊断与高杠杆源头修复指引",
        "",
        "本章基于原模板只读法医检验：4 个根因聚类与 `brokenRefPatterns`、`vlookupOutOfBounds`、"
        "`subject_acceptance.json`、`subject_layouts.json` 闭合；修复动作只给出维护方决策所需事实，"
        "不由本仓库自动改写模板公式或猜 #REF! 引用。",
        "",
        "### 5.1 四大聚类精确根因表",
        "",
        "| 聚类 | 范围 | 模板数 | 位置/格数 | 精确根因 | 维护方动作 |",
        "| --- | --- | ---: | ---: | --- | --- |",
    ])
    for cluster in forensic["clusters"]:
        lines.append(
            _row(
                f"{cluster['title']}（`{cluster['id']}`）",
                cluster["scope"],
                cluster["count"],
                cluster["locationCount"],
                cluster["rootCause"],
                cluster["action"],
            )
        )
    lines.append("")
    for number, cluster in enumerate(forensic["clusters"], 1):
        lines.extend([
            f"#### 5.1.{number} {cluster['title']}（`{cluster['id']}`）",
            "",
            f"- 范围：{cluster['scope']}",
            f"- 模板数 / 位置格数：{cluster['count']} / {cluster['locationCount']}",
            f"- 事实：{cluster['description']}",
            f"- 根因：{cluster['rootCause']}",
            f"- 维护方动作：{cluster['action']}",
        ])
        if cluster.get("procedureText"):
            lines.append(f"- 对应程序条文：{cluster['procedureText']}")
        lines.append("")
        if cluster["id"] == "c28-merged-slave-ghost":
            lines.extend([
                "| 模板 | templateId | 工作表 | 合并区 | 主格/标签 | 幽灵格/公式 | 完好可见格/公式 | 完好合并区 |",
                "| --- | --- | --- | --- | --- | --- | --- | --- |",
            ])
            for entry in cluster["templates"]:
                lines.append(
                    _row(
                        f"{entry['code']} {entry['name']}",
                        entry["templateId"],
                        entry["sheet"],
                        entry["mergedRange"],
                        f"{entry['masterCell']} {entry['masterLabel']}",
                        f"{entry['ghostCell']} `{entry['ghostFormula']}`",
                        f"{entry['intactVisibleCell']} `{entry['intactVisibleFormula']}`",
                        entry["intactMergedRange"] or "—",
                    )
                )
            lines.append("")
        elif cluster["id"] == "d38-confirmation-index-label":
            lines.extend([
                "健康同系模板实证：",
                "",
                "| 模板 | templateId | 位置 | 索引值 | 索引类型 | 《目录》条目 |",
                "| --- | --- | --- | --- | --- | --- |",
            ])
            for example in cluster["healthySiblingExamples"]:
                lines.append(
                    _row(
                        f"{example['code']} {example['name']}",
                        example["templateId"],
                        example["location"],
                        example["indexValue"],
                        example["indexKind"],
                        f"{example['directorySheet']} / {example['directoryEntry']}",
                    )
                )
            lines.extend([
                "",
                f"断链模板（{cluster['count']}）：",
                "",
                "| 模板 | templateId | 位置（分类） |",
                "| --- | --- | --- |",
            ])
            for entry in cluster["templates"]:
                classification = "实际" if entry["classification"] == "actual" else "潜在"
                lines.append(
                    _row(
                        f"{entry['code']} {entry['name']}",
                        entry["templateId"],
                        f"`{entry['location']}`（{classification}）",
                    )
                )
            lines.append("")
        elif cluster["id"] == "eb-ki-custody-index-label":
            lines.extend([
                "| 模板 | templateId | 位置 | 公式 | 上方监盘表索引 | 下方纯文本索引 |",
                "| --- | --- | --- | --- | --- | --- |",
            ])
            for entry in cluster["templates"]:
                lines.append(
                    _row(
                        f"{entry['code']} {entry['name']}",
                        entry["templateId"],
                        entry["location"],
                        f"`{entry['formula']}`",
                        f"{entry['upperIndexRange']} `{entry['upperIndexFormula']}` → {entry['upperIndexTarget']}",
                        entry["lowerPlainTextIndex"],
                    )
                )
            lines.append("")
        elif cluster["id"] == "vlookup-deleted-mapping-col":
            lines.extend([
                "健康对照模板实证：",
                "",
                "| 模板 | templateId | 工作表 | table_array | 列数 | col_index_num | 映射列 |",
                "| --- | --- | --- | --- | ---: | ---: | --- |",
            ])
            for example in cluster["healthySiblingExamples"]:
                lines.append(
                    _row(
                        f"{example['code']} {example['name']}",
                        example["templateId"],
                        example["sheet"],
                        example["tableArray"],
                        example["tableArrayColumns"],
                        example["colIndexNum"],
                        f"{example['mappingColumn']} 列（{example['mappingColumnLabel']}）",
                    )
                )
            lines.extend([
                "",
                "| 模板 | templateId | 工作表 | table_array | 列数 | col_index_num | 格数 | 位置 |",
                "| --- | --- | --- | --- | ---: | ---: | ---: | --- |",
            ])
            for entry in cluster["templates"]:
                lines.append(
                    _row(
                        f"{entry['code']} {entry['name']}",
                        entry["templateId"],
                        entry["sheet"],
                        entry["tableArray"],
                        entry["tableArrayColumns"],
                        entry["colIndexNum"],
                        entry["count"],
                        "、".join(f"`{location}`" for location in entry["locations"]),
                    )
                )
            lines.append("")

    single_point_groups = single_point_high_leverage_groups(evidence)
    single_point_templates = sum(
        len(group["templates"]) for group in single_point_groups
    )
    lines.extend([
        "### 5.2 单点 #REF! 高杠杆优先修复清单（改1格即可清零该模板全部 #REF!）",
        "",
        "以下清单由 `brokenRefPatterns.templates` 自动汇总：凡 `count == 1` 的模板全部列出，"
        "每份只需修复唯一一格即可清零该模板全部公式级 `#REF!`。按法医聚类分组；"
        "未归入四聚类的单点按原共享模式单列。",
        "",
        f"- 单点模板合计：{single_point_templates} 份",
        "",
        "| 分组 | 模板 | templateId | 唯一 #REF! 位置 | 原共享模式 |",
        "| --- | --- | --- | --- | --- |",
    ])
    for group in single_point_groups:
        for entry in group["templates"]:
            lines.append(
                _row(
                    group["label"],
                    f"{entry['code']} {entry['name']}",
                    entry["templateId"],
                    f"`{entry['location']}`",
                    f"{entry['patternLabel']}（`{entry['patternId']}`）",
                )
            )
    lines.extend([
        "",
        "### 5.3 修复与复验纪律",
        "",
        "- 只由模板维护方在原模板修复；本仓库不自动删除或改写任何模板公式，不猜测 #REF! 的修复行号或目录条目。",
        "- C28：只清除合并从属格 C28 的幽灵公式；D28 的完好公式无需改动，也不得因 C28 报错而改写 D28 或拆散合并区。",
        "- D38：由维护方核对各表《目录》目标函证条目后，改为已核实的新引用或纯文本索引号；不自动猜行。",
        "- EB/KI：由维护方确认改指本表既有函证汇总索引、填写纯文本索引或留空；不自动猜行。",
        "- VLOOKUP：由维护方在“补回映射列并扩宽 table_array 至 2 列”与“改为单列/静态科目名”之间拍板。",
        "- 修复后必须重跑空白重算、真实 Excel 完整交付复核与本文件 check；不得修改 `subject_acceptance.json` "
        "等既有登记状态，严禁为通过而降低审核门禁。",
        "",
    ])

    lines.extend([
        "## 6. 生成与校验",
        "",
        "- 生成：`python -B scripts/render_maintainer_pack.py build`",
        "- 校验：`python -B scripts/render_maintainer_pack.py check`",
        "- 只读输入：`docs/maintainer-defects-evidence.json`、`docs/broken-ref-review.md`、"
        "`workpaper_quickfill/blank_errors.json`、`workpaper_quickfill/subject_acceptance.json`、"
        "`workpaper_quickfill/subject_layouts.json`。",
        "- 闭合断言：全部 `templateId` 在验收清单与布局清单中名称/代码一致；"
        "坏引用与 `broken-ref-review.md` 的 34 份 / 77 处（57 实际 + 20 潜在）闭合；"
        "57 处实际 `#REF!` 与 26 处 VLOOKUP `#REF!` 在 `blank_errors.json` 中逐格为 `#REF!`；"
        "R12–R13 实测求和截断闭合到 11 份 / 62 处，并按 `(location, sumRange)` 去重与排序；"
        "4 个法医聚类闭合到 brokenRefPatterns / vlookupOutOfBounds，D38 健康对照 EA 新 / EC 新 / ED 新 "
        "与 VLOOKUP 健康对照 HJ 均经体检，单点高杠杆清单覆盖全部 "
        f"{single_point_templates} 份 `count == 1` 模板。",
        "- 本文件与证据 JSON 均不含盘符路径或用户目录路径；重复生成逐字节一致。",
        "",
    ])
    return "\n".join(lines).rstrip("\n") + "\n"


def build() -> int:
    evidence = build_model()
    text = render_document(evidence)
    _validate_no_absolute_path(text, "maintainer-defect-pack.md")
    with PACK_PATH.open("w", encoding="utf-8", newline="\n") as handle:
        handle.write(text)
    summary = evidence["brokenRefPatterns"]["summary"]
    print(
        "[maintainer-pack] built docs/maintainer-defect-pack.md: "
        f"brokenRefs={summary['locations']} ({summary['actual']} actual + {summary['latent']} latent) "
        f"vlookup={evidence['vlookupOutOfBounds']['summary']['locations']} "
        f"sumRange={evidence['sumRangeTruncated']['summary']['liveFindings']}+"
        f"{evidence['sumRangeTruncated']['summary']['historicalFindings']}"
    )
    return 0


def check() -> int:
    evidence = build_model()
    expected = render_document(evidence).encode("utf-8")
    if not PACK_PATH.is_file():
        print(
            "[maintainer-pack] FAILED: docs/maintainer-defect-pack.md 不存在，请先运行 build",
            file=sys.stderr,
        )
        return 1
    if PACK_PATH.read_bytes().replace(b"\r\n", b"\n") != expected.replace(b"\r\n", b"\n"):
        print(
            "[maintainer-pack] FAILED: docs/maintainer-defect-pack.md 与当前证据不一致或已陈旧；"
            "请重新运行 python -B scripts/render_maintainer_pack.py build",
            file=sys.stderr,
        )
        return 1
    print("[maintainer-pack] check OK")
    return 0


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=("build", "check"))
    args = parser.parse_args(argv)
    try:
        return build() if args.command == "build" else check()
    except (OSError, UnicodeError, ValueError, KeyError, TypeError) as exc:
        print(f"[maintainer-pack] FAILED: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
