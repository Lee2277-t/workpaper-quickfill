#!/usr/bin/env python3
"""Render and verify the remediation checklist for the 107 blocked templates.

The checklist is derived only from read-only evidence already stored in this
repository.  No original template binary, desktop Excel instance or external
service is opened.

Usage:
    python -B scripts/render_remediation_checklist.py build
    python -B scripts/render_remediation_checklist.py check

``build`` writes docs/template-remediation-checklist.md.  ``check`` rebuilds
the same text in memory and exits non-zero when the checked-in document is
missing or stale.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
LAYOUTS_PATH = ROOT / "workpaper_quickfill" / "subject_layouts.json"
ACCEPTANCE_PATH = ROOT / "workpaper_quickfill" / "subject_acceptance.json"
BLANK_ERRORS_PATH = ROOT / "workpaper_quickfill" / "blank_errors.json"
EXTERNAL_EVIDENCE_PATH = ROOT / "docs" / "external-function-evidence.json"
QUOTE_REVIEW_PATH = ROOT / "docs" / "quote-review.md"
BROKEN_REF_REVIEW_PATH = ROOT / "docs" / "broken-ref-review.md"
R3_TRIAGE_PATH = ROOT / "docs" / "r3-triage-review.md"
DELIVERY_BATCH_PATH = ROOT / "docs" / "delivery-batch.json"
CHECKLIST_PATH = ROOT / "docs" / "template-remediation-checklist.md"

EXPECTED_BUCKET_COUNTS = {"P1": 0, "P2": 49, "P3": 2, "P4": 2, "P5": 5, "P6": 49}
# Historical R3 baseline before the R11 P1 promotion.  The current buckets must
# equal this baseline with P1's five templates moved out to full-passed.
EXPECTED_R3_BUCKET_COUNTS = {"P1": 5, "P2": 49, "P3": 2, "P4": 2, "P5": 5, "P6": 49}
EXPECTED_BLOCKED_COUNT = 107
EXPECTED_BLOCKED_ERROR_CELLS = 1145
EXPECTED_BLANK_ERROR_FILES = 114
EXPECTED_QUOTE_TEMPLATE_COUNT = 49
EXPECTED_QUOTE_CELL_COUNT = 57

BUCKET_ORDER = ("P1", "P2", "P3", "P4", "P5", "P6")
BUCKET_LABELS = {
    "P1": "P1 · 零公式硬缺陷/可优先验证解锁",
    "P2": "P2 · 纯中文弯引号型",
    "P3": "P3 · 纯 #REF! 型",
    "P4": "P4 · 空白零错但审核拦截型",
    "P5": "P5 · 外接函数 + 弯引号混合型",
    "P6": "P6 · 复合多缺陷型",
}
ERROR_TYPES = ("#NAME?", "#REF!", "#DIV/0!", "#VALUE!", "#NUM!", "#N/A")

R3_LABEL_TO_BUCKET = {
    "纯弯引号型": "P2",
    "非弯引号纯#NAME?型": "P5",
    "纯#REF!型": "P3",
    "纯#DIV/0!/#VALUE!/#NUM!型": "P1",
    "复合多缺陷型": "P6",
    "空白零错但仍blocked": "P4",
}

PROMOTED_P1_NAMES = {
    "I 现金流量表.xlsx",
    "EF 应收利息（新准则）.xlsx",
    "EF 应收利息（旧准则）.xlsx",
    "EG-应收股利（新准则）.xlsx",
    "EG. 应收股利（旧准则）.xlsx",
}
R11_PROMOTION_NOTE = (
    "原 P1 的 5 份模板（I 现金流量表、EF 应收利息（新/旧准则）、EG 应收股利（新/旧准则））"
    "已于 R11 补齐目录期间与检查表 D13/D23 后实测重算 0 错并通过真实后台 Excel 完整交付"
    "（exit 0、acceptedErrors=0、公式保真/求和范围/Excel 错误/effective 均为 true），"
    "已从 blocked 晋升为 full-passed 并移出受阻清单；R3 的 5 份分类仅保留为历史基准。"
)


def _read_json(path: Path):
    return json.loads(path.read_text(encoding="utf-8"))


def _read_text(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def _natural_key(value: str):
    return tuple(int(part) if part.isdigit() else part for part in re.split(r"(\d+)", value))


def _sort_locations(locations):
    return sorted(locations, key=_natural_key)


def _table_rows(text: str):
    for line in text.splitlines():
        stripped = line.strip()
        if not (stripped.startswith("|") and stripped.endswith("|")):
            continue
        cells = [cell.strip() for cell in stripped[1:-1].split("|")]
        if cells:
            yield cells


def _normalize_label(value: str) -> str:
    return re.sub(r"[`*\s]", "", value)


def parse_quote_review(text: str):
    """Return the 49 completely matched quote-review rows keyed by templateId."""
    rows = {}
    for cells in _table_rows(text):
        if len(cells) < 7 or not re.fullmatch(r"[0-9a-f]{12}", cells[0]):
            continue
        template_id, name, location_text, count_text, _unmatched, _extra, conclusion = cells[:7]
        if conclusion != "完全吻合":
            raise ValueError(f"quote-review 存在非完全吻合行：{template_id} {name}")
        locations = [item.strip() for item in location_text.split("<br>") if item.strip()]
        try:
            count = int(count_text)
        except ValueError as exc:
            raise ValueError(f"quote-review 行计数无效：{template_id} {count_text!r}") from exc
        if template_id in rows:
            raise ValueError(f"quote-review 模板重复：{template_id}")
        if count != len(locations):
            raise ValueError(
                f"quote-review 行 {template_id} 计数 {count} 与位置数 {len(locations)} 不一致"
            )
        rows[template_id] = {
            "name": name,
            "locations": locations,
            "count": count,
        }
    if len(rows) != EXPECTED_QUOTE_TEMPLATE_COUNT:
        raise ValueError(
            f"quote-review 模板数应为 {EXPECTED_QUOTE_TEMPLATE_COUNT}，实际 {len(rows)}"
        )
    total = sum(row["count"] for row in rows.values())
    if total != EXPECTED_QUOTE_CELL_COUNT:
        raise ValueError(f"quote-review 目标格总数应为 {EXPECTED_QUOTE_CELL_COUNT}，实际 {total}")
    return rows


def parse_r3_counts(text: str):
    """Parse the six mutually exclusive counts from r3-triage-review.md."""
    counts = {}
    for cells in _table_rows(text):
        if len(cells) < 2:
            continue
        bucket = R3_LABEL_TO_BUCKET.get(_normalize_label(cells[0]))
        if bucket is None:
            continue
        try:
            counts[bucket] = int(cells[1].replace("*", "").strip())
        except ValueError:
            continue
    if set(counts) != set(BUCKET_ORDER):
        missing = sorted(set(BUCKET_ORDER) - set(counts))
        raise ValueError(f"r3-triage-review 缺少分桶计数：{', '.join(missing)}")
    return counts


def parse_broken_ref_review(text: str):
    """Parse the global broken-reference totals and JE's latent rows."""
    total_templates = None
    total_locations = None
    match = re.search(r"(\d+)\s*份模板、(\d+)\s*个含真正", text)
    if match:
        total_templates = int(match.group(1))
        total_locations = int(match.group(2))

    totals = {}
    je_latent = None
    for cells in _table_rows(text):
        if len(cells) < 3:
            continue
        label = cells[0]
        if "当前实际" in label and "A：" in label:
            totals["actual"] = int(cells[1])
        elif "当前未触发的坏引用" in label and "B：" in label:
            totals["latent"] = int(cells[1])
        elif label.startswith("B-IF"):
            totals["latent_if"] = int(cells[1])
        elif label.startswith("B-SUMIF"):
            totals["latent_sumif"] = int(cells[1])
        if "JE 程序表" in label and len(cells) >= 4:
            je_latent = int(cells[3])
    required = {"actual", "latent", "latent_if", "latent_sumif"}
    if not required <= set(totals) or total_templates is None or total_locations is None:
        raise ValueError("broken-ref-review 缺少 34/77 或 57/20 汇总数据")
    if totals["actual"] + totals["latent"] != total_locations:
        raise ValueError("broken-ref-review 实际/潜在合计与 77 不相符")
    if totals["latent_if"] + totals["latent_sumif"] != totals["latent"]:
        raise ValueError("broken-ref-review B-IF/B-SUMIF 合计与 20 不相符")
    if je_latent is None:
        raise ValueError("broken-ref-review 缺少 JE 程序表潜在坏引用计数")
    return {
        "templates": total_templates,
        "locations": total_locations,
        "actual": totals["actual"],
        "latent": totals["latent"],
        "latent_if": totals["latent_if"],
        "latent_sumif": totals["latent_sumif"],
        "je_latent": je_latent,
    }


def _new_error_locations(version):
    return _sort_locations(
        {
            f"{item['sheet']}!{item['cell']}"
            for item in version.get("newErrors", [])
        }
    )


def _error_counts(errors):
    counter = Counter(errors.values())
    unknown = set(counter) - set(ERROR_TYPES)
    if unknown:
        raise ValueError(f"出现未登记的错误值类型：{', '.join(sorted(unknown))}")
    return {error_type: counter.get(error_type, 0) for error_type in ERROR_TYPES}


def _function_text(counts):
    if not counts:
        return "—"
    return "、".join(f"{name}×{count}" for name, count in sorted(counts.items()))


def _record_for(sha, template, errors, external_version, delivery_record):
    error_counts = _error_counts(errors)
    return {
        "sha256": sha,
        "templateId": template["templateId"][:12],
        "code": template["code"],
        "name": template["name"],
        "status": template["status"],
        "errors": {address: errors[address] for address in _sort_locations(errors)},
        "errorCount": len(errors),
        "errorCounts": error_counts,
        "actualRefCount": error_counts["#REF!"],
        "xllDirectCallCount": int(
            external_version.get("directCallCount", 0) if external_version else 0
        ),
        "xllFunctionCellCounts": dict(
            external_version.get("directCallFunctionCellCounts", {}) if external_version else {}
        ),
        "xllNewErrorLocations": (
            _new_error_locations(external_version) if external_version else []
        ),
        "xllNewErrorCount": (
            int(external_version.get("newErrorCount", 0)) if external_version else 0
        ),
        "quoteErrorLocations": [],
        "knownIssues": list(template.get("knownIssues", [])),
        "delivery": delivery_record,
    }


def build_model():
    """Load read-only evidence, classify the 107 blocked templates and validate it."""
    layouts = _read_json(LAYOUTS_PATH)
    acceptance = _read_json(ACCEPTANCE_PATH)
    blank_errors = _read_json(BLANK_ERRORS_PATH)
    external = _read_json(EXTERNAL_EVIDENCE_PATH)
    delivery_batch = _read_json(DELIVERY_BATCH_PATH)
    quote_review = parse_quote_review(_read_text(QUOTE_REVIEW_PATH))
    r3_counts = parse_r3_counts(_read_text(R3_TRIAGE_PATH))
    broken_ref = parse_broken_ref_review(_read_text(BROKEN_REF_REVIEW_PATH))

    templates = acceptance.get("templates")
    if not isinstance(templates, dict) or len(templates) != 130:
        raise ValueError("subject_acceptance 模板数应为 130")
    if len(layouts) != 130:
        raise ValueError("subject_layouts 模板数应为 130")

    blocked = {
        sha: template
        for sha, template in templates.items()
        if template.get("status") == "blocked"
    }
    if len(blocked) != EXPECTED_BLOCKED_COUNT:
        raise ValueError(
            f"subject_acceptance blocked 应为 {EXPECTED_BLOCKED_COUNT}，实际 {len(blocked)}"
        )
    full_passed_ids = {
        template["templateId"]
        for template in templates.values()
        if template.get("status") == "full-passed"
    }
    promoted_p1 = sorted(
        (
            {
                "templateId": template["templateId"],
                "code": template["code"],
                "name": template["name"],
                "status": template["status"],
            }
            for template in templates.values()
            if template.get("status") == "full-passed"
            and template.get("name") in PROMOTED_P1_NAMES
        ),
        key=lambda item: (item["code"], item["name"], item["templateId"]),
    )
    if (
        len(promoted_p1) != len(PROMOTED_P1_NAMES)
        or {item["name"] for item in promoted_p1} != PROMOTED_P1_NAMES
    ):
        raise ValueError("subject_acceptance 缺少 R11 晋升的 P1 5 份 full-passed 记录")
    if {item["code"] for item in promoted_p1} != {"I", "EF", "EG"}:
        raise ValueError("R11 晋升的 P1 5 份代码集合不符")

    for sha, template in templates.items():
        if template.get("templateId") != sha[:12]:
            raise ValueError(f"templateId 与 SHA-256 前缀不一致：{sha}")
        layout = layouts.get(sha)
        if layout is None:
            raise ValueError(f"subject_layouts 缺少模板：{sha[:12]}")
        if layout.get("code") != template.get("code") or layout.get("name") != template.get("name"):
            raise ValueError(f"subject_layouts 与 subject_acceptance 代码/名称不一致：{sha[:12]}")
        if sha not in blank_errors:
            if template.get("status") == "blocked":
                raise ValueError(f"受阻模板缺少空白重算记录：{sha[:12]}")
        elif not isinstance(blank_errors[sha], dict):
            raise ValueError(f"blank_errors 记录不是对象：{sha[:12]}")

    external_by_sha = {}
    for version in external.get("versions", []):
        sha = version["sha256"]
        if sha in external_by_sha:
            raise ValueError(f"external-function-evidence 版本重复：{sha[:12]}")
        if sha not in templates:
            raise ValueError(f"external-function-evidence 含未登记版本：{sha[:12]}")
        if version.get("templateId") != sha[:12]:
            raise ValueError(f"外接函数证据 templateId 与 SHA-256 不一致：{sha[:12]}")
        external_by_sha[sha] = version
    registered_scan = external.get("rootScan", {}).get("registered", {})
    if registered_scan.get("filesWithDirectCalls") != len(external_by_sha):
        raise ValueError("外接函数证据 registered 文件数与 versions 不一致")
    if registered_scan.get("directCallCells") != sum(
        int(item.get("directCallCount", 0)) for item in external_by_sha.values()
    ):
        raise ValueError("外接函数证据 registered 直接调用格数与 versions 合计不一致")

    delivery_by_sha = {item["templateSha256"]: item for item in delivery_batch}
    if len(delivery_by_sha) != len(delivery_batch):
        raise ValueError("delivery-batch 存在重复 templateSha256")
    for code in ("HN", "JE"):
        failed = [
            item
            for item in delivery_batch
            if item.get("code") == code and item.get("attempted") and not item.get("passed")
        ]
        if len(failed) != 1:
            raise ValueError(f"delivery-batch 应有且仅有 1 条失败的 {code} 记录")

    buckets = {key: [] for key in BUCKET_ORDER}
    classified_ids = []
    quote_matched = set()
    for sha, template in sorted(
        blocked.items(),
        key=lambda item: (
            item[1].get("code", ""),
            item[1].get("name", ""),
            item[1].get("templateId", ""),
        ),
    ):
        errors = blank_errors.get(sha, {})
        template_id = template["templateId"]
        external_version = external_by_sha.get(sha)
        delivery_record = delivery_by_sha.get(sha)

        quote_row = quote_review.get(template_id)
        if quote_row is not None:
            if template.get("name") != quote_row["name"]:
                raise ValueError(f"quote-review 名称不一致：{template_id}")
            if set(errors) != set(quote_row["locations"]):
                raise ValueError(f"quote-review 位置与 blank_errors 不一致：{template_id}")
            if set(errors.values()) != {"#NAME?"}:
                raise ValueError(f"quote-review 模板含非 #NAME? 错误：{template_id}")
            if len(errors) != quote_row["count"]:
                raise ValueError(f"quote-review 格数与 blank_errors 不一致：{template_id}")
            bucket = "P2"
            quote_matched.add(template_id)
        elif errors and set(errors.values()) == {"#REF!"}:
            bucket = "P3"
        elif not errors:
            bucket = "P4"
        elif errors and set(errors.values()) <= {"#DIV/0!", "#VALUE!", "#NUM!"}:
            bucket = "P1"
        else:
            new_locations = set(_new_error_locations(external_version)) if external_version else set()
            pre_existing = set(errors) - new_locations
            if (
                errors
                and set(errors.values()) == {"#NAME?"}
                and external_version is not None
                and int(external_version.get("directCallCount", 0)) > 0
                and pre_existing
            ):
                bucket = "P5"
            else:
                bucket = "P6"

        record = _record_for(sha, template, errors, external_version, delivery_record)
        if bucket == "P5":
            record["quoteErrorLocations"] = _sort_locations(pre_existing)
        buckets[bucket].append(record)
        classified_ids.append(template_id)

    counts = {key: len(buckets[key]) for key in BUCKET_ORDER}
    if counts != EXPECTED_BUCKET_COUNTS:
        raise ValueError(f"互斥分桶计数不符：{counts} != {EXPECTED_BUCKET_COUNTS}")
    if r3_counts != EXPECTED_R3_BUCKET_COUNTS:
        raise ValueError(
            f"r3-triage-review 历史基准计数不符：{r3_counts} != {EXPECTED_R3_BUCKET_COUNTS}"
        )
    expected_from_r3 = {
        key: r3_counts[key] - (len(promoted_p1) if key == "P1" else 0)
        for key in BUCKET_ORDER
    }
    if counts != expected_from_r3:
        raise ValueError(
            f"历史基准扣除 R11 晋升 P1 后应为 {expected_from_r3}，实际 {counts}"
        )
    if len(classified_ids) != len(set(classified_ids)):
        raise ValueError("互斥分桶出现重复 templateId")
    if len(classified_ids) != sum(counts.values()):
        raise ValueError("互斥分桶分类数不等于受阻总数")
    blocked_ids = {template["templateId"] for template in blocked.values()}
    if set(classified_ids) != blocked_ids:
        raise ValueError("互斥分桶 templateId 集合与 blocked 集合不一致")
    if set(classified_ids) & full_passed_ids:
        raise ValueError("互斥分桶混入 full-passed 模板")
    if quote_matched != set(quote_review):
        raise ValueError("quote-review 49 份未全部归入 P2")

    # P6 is ordered by workload: most blank error cells first, then stable keys.
    buckets["P6"].sort(
        key=lambda record: (
            -record["errorCount"],
            record["code"],
            record["name"],
            record["templateId"],
        )
    )
    if any(len(set(record["errors"].values())) < 2 for record in buckets["P6"]):
        raise ValueError("P6 复合多缺陷型中出现单一错误值模板")

    bucket_error_cells = {
        key: sum(record["errorCount"] for record in buckets[key]) for key in BUCKET_ORDER
    }
    if bucket_error_cells["P4"] != 0:
        raise ValueError("P4 空白零错型不应含错误格")
    if len(blank_errors) != EXPECTED_BLANK_ERROR_FILES:
        raise ValueError(
            f"blank_errors 应保留 {EXPECTED_BLANK_ERROR_FILES} 份历史记录，实际 {len(blank_errors)}"
        )
    blocked_error_total = sum(len(blank_errors.get(sha, {})) for sha in blocked)
    if sum(bucket_error_cells.values()) != blocked_error_total:
        raise ValueError("分桶错误格合计与 blocked 模板的 blank_errors 总格数不一致")
    if sum(bucket_error_cells.values()) != EXPECTED_BLOCKED_ERROR_CELLS:
        raise ValueError(
            f"受阻模板空白错误格应为 {EXPECTED_BLOCKED_ERROR_CELLS}，"
            f"实际 {sum(bucket_error_cells.values())}"
        )

    return {
        "buckets": buckets,
        "bucket_counts": counts,
        "bucket_error_cells": bucket_error_cells,
        "blocked_ids": sorted(blocked_ids),
        "promoted_p1": promoted_p1,
        "quote_review": quote_review,
        "r3_counts": r3_counts,
        "broken_ref": broken_ref,
        "external": {
            "versions": len(external_by_sha),
            "directCallCells": sum(
                int(item.get("directCallCount", 0)) for item in external_by_sha.values()
            ),
            "newErrorVersions": external.get("summary", {}).get("newErrorVersions"),
            "newErrorCells": external.get("summary", {}).get("newErrorCells"),
        },
        "deliveryBatchCount": len(delivery_batch),
        "acceptanceEvidenceDate": acceptance.get("evidenceDate", ""),
        "evidenceDate": {
            "acceptance": acceptance.get("evidenceDate", ""),
            "external": external.get("generatedOn", ""),
        },
    }


def _cell(value) -> str:
    return str(value).replace("|", "\\|").replace("\n", " ")


def _row(*cells) -> str:
    return "| " + " | ".join(_cell(cell) for cell in cells) + " |"


def _code_list(locations) -> str:
    if not locations:
        return "—"
    return "<br>".join(f"`{location}`" for location in locations)


def _error_type_cell(record, error_type: str) -> str:
    value = record["errorCounts"].get(error_type, 0)
    return str(value) if value else "—"


def _overview_rows(model):
    rules = {
        "P1": "仅 #DIV/0!/#VALUE!/#NUM!，无 #NAME?/#REF!；原 5 份已于 R11 完整交付通过并晋升 full-passed，当前无受阻",
        "P2": "仅 #NAME?，错误坐标与 quote-review 完全吻合",
        "P3": "仅 #REF!（HI 新/旧各 1 格，分析表!J2）",
        "P4": "空白重算 0 错，但完整交付被求和范围/Excel 错误门禁拦截",
        "P5": "仅 #NAME?，含 _xll.* 直接调用且保留原有弯引号 #NAME? 格",
        "P6": "其余至少两类错误值并存（含外接函数、坏引用与公式级联）",
    }
    rows = []
    for key in BUCKET_ORDER:
        rows.append(
            _row(
                BUCKET_LABELS[key],
                model["bucket_counts"][key],
                model["r3_counts"][key],
                model["bucket_error_cells"][key],
                rules[key],
            )
        )
    rows.append(
        _row(
            "**合计**",
            f"**{sum(model['bucket_counts'].values())}**",
            f"**{sum(model['r3_counts'].values())}（R3 历史基准）**",
            f"**{sum(model['bucket_error_cells'].values())}**",
            f"与 subject_acceptance 的 {EXPECTED_BLOCKED_COUNT} 份 blocked 完全一致；"
            f"R3 基准中的 P1 5 份已晋升，移出受阻集合",
        )
    )
    return rows


def _p1_section(model) -> list[str]:
    lines = [
        "## 4. P1 · 零公式硬缺陷/可优先验证解锁（0 份受阻；原 5 份已于 R11 晋升）",
        "",
        R11_PROMOTION_NOTE,
        "",
        "以下 5 份仅作为 R11 晋升记录列示，均已不在 `subject_acceptance` 的 `blocked` "
        "集合中，也不计入受阻模板总数：",
        "",
        "| 代码 | 模板名 | templateId | R11 后状态 |",
        "| --- | --- | --- | --- |",
    ]
    for record in model["promoted_p1"]:
        lines.append(
            _row(
                record["code"],
                record["name"],
                f"`{record['templateId']}`",
                record["status"],
            )
        )
    lines.append("")
    lines.append(
        "- 晋升证据来自 R11 真实桌面 Excel 串行复验（`delivery-selection.json` 5 条记录的 "
        "`passed=true`、`exitCode=0`、`acceptedErrors=0`、`oraclePassed=true` 且四项检查全为 true），"
        "已并入 `docs/delivery-batch.json` 的 22 条完整批次记录；`blank_errors.json` 的 "
        "114 份历史空白重算证据保持原样未删除。"
    )
    lines.append("")
    return lines


def _p2_section(model) -> list[str]:
    lines = [
        "## 5. P2 · 纯中文弯引号型（49 份，57 格）",
        "",
        "这 49 份的空白重算错误全部是 `#NAME?`，且错误坐标集合与 `docs/quote-review.md` 的 "
        "49 份、57 格逐份完全吻合。源头修复是机械替换：只把公式中的中文弯引号"
        "“ ”（U+201C / U+201D）替换为 ASCII 双引号 `\"`（U+0022）。",
        "",
        "| 代码 | 模板名 | templateId | 错格数 | 精确坐标（工作表!单元格） |",
        "| --- | --- | --- | ---: | --- |",
    ]
    for record in model["buckets"]["P2"]:
        lines.append(
            _row(
                record["code"],
                record["name"],
                f"`{record['templateId']}`",
                record["errorCount"],
                _code_list(record["errors"]),
            )
        )
    lines.extend(
        [
            "",
            f"- 小计：{len(model['buckets']['P2'])} 份、"
            f"{sum(record['errorCount'] for record in model['buckets']['P2'])} 格；"
            f"quote-review 目标数 {sum(row['count'] for row in model['quote_review'].values())} 格。",
            "",
            "### 机械替换修复指引",
            "",
            "1. 先复制原模板到独立工作副本并记录原 SHA-256；原件只读，不直接改库内模板。",
            "2. 逐份按上表坐标定位公式，只替换中文弯引号 “ ” 为 ASCII `\"`；同一格多个弯引号全部替换。"
            "不要改字符串业务文本、公式结构、工作表名、样式、合并格、宏或其他公式。",
            "3. 不因 P2 属于“纯弯引号”就整批盲改；每份先确认目标格的 `#NAME?` 确实由弯引号造成，"
            "再修复并记录修改前后错误坐标。",
            "4. 修复后在目标 Excel 环境打开工作副本并完整重算，确认目标格恢复为正常结果或空值，"
            "且没有新增错误；继续执行独立审核，不得用跳过审核或放宽门禁的方式放行。",
            "",
            "### 修复后复验命令",
            "",
            "以下命令均在仓库根目录执行，`<...>` 替换为实际副本路径；不含本机绝对路径：",
            "",
            "```text",
            "python -B quickfill.py subjects --template \"<修复后的模板副本.xlsx>\" --compact",
            "python -B scripts/quote_report.py \"<复核输入.json>\"",
            "python -B scripts/render_remediation_checklist.py check",
            "```",
            "",
            "- `subjects --template` 用于只读复核 `formulaPreflight.ifCurlyQuoteLocations`、"
            "`brokenReferenceBreakdown` 与 `blankRecalcErrors` 是否已清除本次缺陷。",
            "- `quote_report.py` 按 `templateId` / `name` / `locations` / `errors` 口径复核"
            "“每个目标原址复现 `#NAME?` 且无额外错误”，修复后应不再以吻合方式通过。",
            "- 完成后由维护方更新证据并重建互斥清单；本脚本不修改模板、验收分级或证据文件。",
            "",
        ]
    )
    return lines


def _p3_section(model) -> list[str]:
    lines = [
        "## 6. P3 · 纯 #REF! 型（2 份）",
        "",
        "| 代码 | 模板名 | templateId | 总错误格 | 精确坐标 | 错误值 |",
        "| --- | --- | --- | ---: | --- | --- |",
    ]
    for record in model["buckets"]["P3"]:
        lines.append(
            _row(
                record["code"],
                record["name"],
                f"`{record['templateId']}`",
                record["errorCount"],
                _code_list(record["errors"]),
                "、".join(sorted(set(record["errors"].values()))),
            )
        )
    lines.extend(
        [
            "",
            "原模板核查指引：",
            "",
            "1. 在原件副本中定位 `分析表!J2` 的公式 XML，确认原引用目标、引用链和业务口径；"
            "优先从原模板备份、同版本发布包或同科目相邻版本核对，不得猜测后直接代填。",
            "2. 若无法从原模板确认可靠源区，保留硬拦截并把证据写清楚；"
            "不得通过签认既有错误、放宽门禁或仅改缓存值放行。",
            "3. 修复源头后重跑空白重算、公式保真与独立审核，并复核 `分析表!J2` 不再为 `#REF!`；"
            "更新验收证据前保持 `blocked`。",
            "",
        ]
    )
    return lines


def _p4_section(model) -> list[str]:
    lines = [
        "## 7. P4 · 空白零错但审核拦截型（2 份）",
        "",
        "| 代码 | 模板名 | templateId | 空白重算错误 | 交付 checks | failures | 已知问题与修订要求 |",
        "| --- | --- | --- | ---: | --- | --- | --- |",
    ]
    notes = {
        "HN": (
            "求和范围截断：基本每股收益求和范围遗漏，第 28 行无类型月份常量；"
            "空白 0 错仍被求和范围门禁拦截，必须从原模板修订，不能放行。"
        ),
        "JE": (
            "程序表 H35:H38 为条件分支 `=IF(Fxx=\"是\",INDEX((#REF!),1,1),\" \")`；"
            "全簿无可靠源区可确认原引用目标，保留硬拦截，必须从原模板修订。"
        ),
    }
    for record in model["buckets"]["P4"]:
        delivery = record["delivery"] or {}
        checks = delivery.get("checks", {})
        check_text = "<br>".join(
            f"{name}={str(value).lower()}" for name, value in sorted(checks.items())
        ) or "—"
        failures = "、".join(f"`{item}`" for item in delivery.get("failures", [])) or "—"
        lines.append(
            _row(
                record["code"],
                record["name"],
                f"`{record['templateId']}`",
                record["errorCount"],
                check_text,
                failures,
                notes[record["code"]],
            )
        )
    broken = model["broken_ref"]
    lines.extend(
        [
            "",
            "**不能因为空白重算 0 错就升级或放行审核门禁。** 这两份必须回到原模板修订：",
            "",
            f"- HN：完整交付 `passed=false`、`checks.sumRanges=false`、`exitCode=1`；"
            "修订基本每股收益的求和范围并补齐第 28 行类型月份常量后，重跑完整交付链路与独立审核。",
            f"- JE：完整交付 `passed=false`、`checks.excelErrors=false`、`exitCode=1`；"
            f"`broken-ref-review` 记录 JE 程序表 `H35:H38` 共 {broken['je_latent']} 处潜在坏引用"
            "（条件分支型，当前 `F35:F38` 为空时返回单空格，选“是”即报 `#REF!`）；"
            "工作簿内无可靠源区，不猜测、不代填，保留拦截。",
            "- 两份的完整交付失败记录来自 `docs/delivery-batch.json`；空白复算记录为 `{}`"
            "（已复算、0 错），不是缺记录，也不能互相替代。",
            "",
        ]
    )
    return lines


def _p5_section(model) -> list[str]:
    lines = [
        "## 8. P5 · 外接函数 + 弯引号混合型（5 份）",
        "",
        "这 5 份只有 `#NAME?`，但错误不是单一来源：每份既有 `_xll.*` 直接调用缺加载项造成的新增 "
        "`#NAME?`，又保留了原模板弯引号 `#NAME?` 格。两类必须同时治理，不能按 49 份纯弯引号批次"
        "直接放行。",
        "",
        "| 代码 | 模板名 | templateId | 总错误格 | _xll.* 直接调用格数/函数（格数） | "
        "外接函数新增错误坐标 | 弯引号 #NAME? 错格数 | 弯引号错格坐标 |",
        "| --- | --- | --- | ---: | --- | --- | ---: | --- |",
    ]
    for record in model["buckets"]["P5"]:
        function_text = (
            f"{record['xllDirectCallCount']}（{_function_text(record['xllFunctionCellCounts'])}）"
            if record["xllDirectCallCount"]
            else "0"
        )
        lines.append(
            _row(
                record["code"],
                record["name"],
                f"`{record['templateId']}`",
                record["errorCount"],
                function_text,
                _code_list(record["xllNewErrorLocations"]),
                len(record["quoteErrorLocations"]),
                _code_list(record["quoteErrorLocations"]),
            )
        )
    lines.extend(
        [
            "",
            "修订要求：",
            "",
            "1. 弯引号格按 P2 的机械替换指引逐格处理（中文 “ ” -> ASCII `\"`），修复后复验目标格。",
            "2. `_xll.*` 直接调用（`_xll.cw_map`、`_xll.cw_clp`、`_xll.cw_lsdesc` 等）不是普通公式替换问题："
            "需核实目标环境加载项安装/启用状态与函数行为，按外接函数证据复核新增 `#NAME?` 链，"
            "不得为了清零错误而删除原公式。",
            "3. 两类缺陷都消除并通过独立审核前保持 `blocked`；验收证据更新后重建本清单。",
            "",
        ]
    )
    return lines


def _p6_section(model) -> list[str]:
    lines = [
        "## 9. P6 · 复合多缺陷型（49 份）",
        "",
        "按工作量排序：总空白错误格数降序，其次按 `code`、模板名、`templateId` 升序；"
        "所有字段均来自仓库只读证据，重复构建应逐字节一致。",
        "",
        "| 工作量序 | 代码 | 模板名 | templateId | 总错格 | #NAME? | #REF! | #DIV/0! | "
        "#VALUE! | #NUM! | #N/A | _xll.* 直接调用 | #REF! 实际错误格 | #REF! 潜在坏引用（公式级） |",
        "| ---: | --- | --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | --- | ---: | --- |",
    ]
    for rank, record in enumerate(model["buckets"]["P6"], start=1):
        function_text = (
            f"{record['xllDirectCallCount']}（{_function_text(record['xllFunctionCellCounts'])}）"
            if record["xllDirectCallCount"]
            else "0"
        )
        lines.append(
            _row(
                rank,
                record["code"],
                record["name"],
                f"`{record['templateId']}`",
                record["errorCount"],
                _error_type_cell(record, "#NAME?"),
                _error_type_cell(record, "#REF!"),
                _error_type_cell(record, "#DIV/0!"),
                _error_type_cell(record, "#VALUE!"),
                _error_type_cell(record, "#NUM!"),
                _error_type_cell(record, "#N/A"),
                function_text,
                record["actualRefCount"],
                "未分份登记",
            )
        )
    all_records = model["buckets"]["P6"]
    xll_records = [record for record in all_records if record["xllDirectCallCount"]]
    type_totals = Counter()
    for record in all_records:
        type_totals.update(
            {key: value for key, value in record["errorCounts"].items() if value}
        )
    lines.extend(
        [
            "",
            "P6 工作量画像：",
            "",
            f"- 共 {len(all_records)} 份、{sum(record['errorCount'] for record in all_records)} 格；"
            f"错误值合计："
            + "、".join(f"`{key}` {type_totals.get(key, 0)}" for key in ERROR_TYPES)
            + "。",
            f"- 含 `_xll.*` 直接调用的模板 {len(xll_records)} 份、"
            f"{sum(record['xllDirectCallCount'] for record in xll_records)} 个直接调用格；"
            "与 P5 的 5 份合计即全部 17 份外接函数直接调用版本。",
            f"- 含实际 `#REF!` 错误格的模板 "
            f"{sum(1 for record in all_records if record['actualRefCount'])} 份、"
            f"{sum(record['actualRefCount'] for record in all_records)} 格；"
            "这些是空白重算错误值，修复时仍要按公式级坏引用逐份核实。",
            "- 既含外接函数又含坏引用/除零/类型错误的模板，应把外接函数复核与其他缺陷分开记录，"
            "避免外接函数 `#NAME?` 级联被误判为普通公式错误。",
            "",
        ]
    )
    return lines


def _evidence_section(model) -> list[str]:
    broken = model["broken_ref"]
    external = model["external"]
    lines = [
        "## 10. 证据口径、边界与校验快照",
        "",
        "### 数据源（全部为仓库内只读证据）",
        "",
        "| 证据文件 | 本清单用法 |",
        "| --- | --- |",
        "| `workpaper_quickfill/subject_layouts.json` | 130 份登记模板的 code、name、tables/toc；校验与验收清单一致 |",
        f"| `workpaper_quickfill/subject_acceptance.json` | {EXPECTED_BLOCKED_COUNT} 份 `blocked` 集合与 "
        f"{130 - EXPECTED_BLOCKED_COUNT} 份 `full-passed` 隔离；templateId/名称交叉校验 |",
        "| `workpaper_quickfill/blank_errors.json` | 114 份空白重算记录；逐份错误格坐标、错误值与错误类型计数 |",
        "| `docs/external-function-evidence.json` | 17 个外接函数版本的直接调用格数、函数分布、新增错误坐标与分类 |",
        "| `docs/quote-review.md` | 49 份、57 格纯弯引号 `#NAME?` 目标坐标与“完全吻合”结论 |",
        "| `docs/broken-ref-review.md` | 34 份、77 个公式级坏引用（57 实际 + 20 潜在）的全局口径与 JE `H35:H38` 证据 |",
        "| `docs/r3-triage-review.md` | R3 历史互斥分类基准（112 份：49+5+2+5+49+2）；其中 P1 5 份已于 R11 晋升 |",
        "| `docs/delivery-batch.json` | 22 条完整交付记录：HN/JE 拦截的 checks/failures 与 R11 5 份通过证据 |",
        "",
        "### 分类边界与计数校验",
        "",
        f"- 验收清单总计 130 份，其中 `blocked` {EXPECTED_BLOCKED_COUNT} 份、`full-passed` "
        f"{130 - EXPECTED_BLOCKED_COUNT} 份；本清单只覆盖 `blocked`，不混入任何 `full-passed`。",
        f"- 互斥分桶：P1/P2/P3/P4/P5/P6 = "
        f"{'/'.join(str(model['bucket_counts'][key]) for key in BUCKET_ORDER)} = "
        f"{sum(model['bucket_counts'].values())}；R3 历史基准为 "
        f"{'/'.join(str(model['r3_counts'][key]) for key in BUCKET_ORDER)}，"
        "扣除 R11 晋升的 P1 5 份后逐桶一致。",
        f"- P2 = {len(model['buckets']['P2'])} 份、{model['bucket_error_cells']['P2']} 格；"
        f"quote-review 49 份、57 格全部吻合；P1 错误格 {model['bucket_error_cells']['P1']}，"
        f"P3 {model['bucket_error_cells']['P3']}，P4 0，P5 {model['bucket_error_cells']['P5']}，"
        f"P6 {model['bucket_error_cells']['P6']}，合计 {sum(model['bucket_error_cells'].values())}。",
        f"- 外接函数证据：{external['versions']} 个版本、{external['directCallCells']} 个直接调用格；"
        f"外部函数新增错误版本 {external.get('newErrorVersions')} 个、"
        f"{external.get('newErrorCells')} 格；"
        f"与 P5（5 份）加 P6 中的 12 份直接调用版本一致。",
        f"- 公式级坏引用全库口径：{broken['templates']} 份模板、{broken['locations']} 个含真正 "
        f"`#REF!` 的公式格 = {broken['actual']} 个当前实际错误 + {broken['latent']} 个当前未触发"
        f"的潜在坏引用（B-IF {broken['latent_if']} + B-SUMIF {broken['latent_sumif']}）。",
        "- **潜在 `#REF!` 的逐份缺口**：既有 `broken-ref-review.md` 只按模式汇总 20 处潜在坏引用并"
        "逐格确认 JE 程序表 `H35:H38` 4 处，未把其余潜在坐标逐份落盘；因此 P6 表的"
        "“#REF! 潜在坏引用（公式级）”统一标为“未分份登记”，不以 0 代替。维护方修复前应对每份"
        "运行 `python -B quickfill.py subjects --template \"<原模板副本.xlsx>\" --compact`，"
        "读取 `formulaPreflight.brokenReferenceBreakdown.actualErrorLocations` 与 "
        "`latentLocations` 逐份补齐。",
        f"- 完整交付批次记录 {model['deliveryBatchCount']} 条；HN/JE 为 attempted=true、"
        "passed=false 的拦截记录，分别在 checks.sumRanges 与 checks.excelErrors 失败；"
        "R11 新增的 I/EF 新/旧/EG 新/旧 5 条为 passed=true 的完整交付通过证据。",
        "- 本脚本只读取仓库内 JSON/Markdown 证据，不打开任何 `.xlsx` 原件、不调用桌面 Excel COM、"
        "不写回模板；文档中不写本机绝对路径、不写客户信息。",
        "",
        "### 复现与自检命令",
        "",
        "```text",
        "python -B scripts/render_remediation_checklist.py build",
        "python -B scripts/render_remediation_checklist.py check",
        "python -B -m unittest tests.test_remediation_checklist -v",
        "python -B scripts/ci.py --quick",
        "```",
        "",
        "`build` 只重写 `docs/template-remediation-checklist.md`；`check` 在内存中重建同一文本，"
        "与已落盘文档逐字节比较，证据或文档不一致时非零退出。排序规则固定，重复 `build` "
        "输出逐字节一致。",
        "",
    ]
    return lines


def render_document(model) -> str:
    lines = [
        f"# {EXPECTED_BLOCKED_COUNT} 份受阻模板源头缺陷汇总修订核对清单",
        "",
        "> 本清单由 `python -B scripts/render_remediation_checklist.py build` 从仓库内只读证据"
        "自动生成，仅用于维护方按份修订与复验排期；不修改原模板、不修改验收分级、不构成交付放行"
        "依据。空白 0 错不等于可交付，任何模板仍须走完整交付与独立审核。",
        "",
        "## 1. 总览",
        "",
        "| 分桶 | 模板数（本脚本推导） | R3 数量 | 空白错误格 | 判定规则 |",
        "| --- | ---: | ---: | ---: | --- |",
        *_overview_rows(model),
        "",
        f"验收证据日期：`{model['evidenceDate']['acceptance']}`；外接函数证据生成日期："
        f"`{model['evidenceDate']['external']}`。P4 的 2 份空白重算 0 错但完整交付被拦截，"
        f"因此 {EXPECTED_BLOCKED_COUNT} 份受阻模板并非全部有空白错误格。",
        "",
        "## 2. 维护方修订原则",
        "",
        "1. **先备份**：先把原模板复制到独立工作副本并登记原 SHA-256/templateId；"
        "库内原件与既有证据保持只读，不批量覆盖、不跳过版本指纹。",
        "2. **逐份核对**：按本清单的代码、模板名、templateId 与坐标逐份确认缺陷来源；"
        "同类问题也要逐份验证，不用批量整列替换代替逐份核对。",
        "3. **严禁跳过独立审核**：不得通过 `acceptedExistingErrors`、放宽占位符/求和范围/Excel "
        "错误门禁、手工改状态或改缓存值把模板改成通过；修复后必须重跑完整交付与独立审核。",
        "4. **严禁改坏原有公式**：只改已证实的缺陷公式，不删除/改写无关公式，不改变样式、"
        "合并格、宏、工作表名和业务字符串；修复后核对公式保真、求和范围与 Excel 错误结果。",
        "5. **不猜测坏引用**：仅凭工作簿内 `#REF!` 无法确认原引用目标的，保留拦截并把已核实证据写清。",
        "6. **证据闭环**：修复并复验后更新对应证据与验收清单，再运行本脚本 `check`，"
        "确认清单与证据保持同步。",
        "",
        "## 3. 复验与回归命令",
        "",
        "以下命令均在仓库根目录执行，`<...>` 替换为实际模板副本或复核输入路径：",
        "",
        "```text",
        "python -B scripts/render_remediation_checklist.py check",
        "python -B -m unittest tests.test_remediation_checklist -v",
        "python -B scripts/ci.py --quick",
        "python -B quickfill.py subjects --template \"<原模板副本.xlsx>\" --compact",
        "python -B scripts/quote_report.py \"<复核输入.json>\"",
        "```",
        "",
        "- `check`：重算清单并逐字节比较，发现文档陈旧或证据不一致即非零退出。",
        "- `unittest`：回归验证分桶计数、受阻 templateId 集合、P2 57 格、无绝对路径与重复生成确定性。",
        "- `ci.py --quick`：仓库级语法、JSON、subjects CLI 与验收状态清单自检。",
        "- `subjects --template`：只读复核目标模板的公式预检、坏引用分类、外接函数与空白重算记录。",
        "- `quote_report.py`：对弯引号诊断输入做口径校验，修复后不应再以完全吻合方式通过。",
        "",
    ]
    lines.extend(_p1_section(model))
    lines.extend(_p2_section(model))
    lines.extend(_p3_section(model))
    lines.extend(_p4_section(model))
    lines.extend(_p5_section(model))
    lines.extend(_p6_section(model))
    lines.extend(_evidence_section(model))
    return "\n".join(lines).rstrip("\n") + "\n"


def build() -> int:
    model = build_model()
    text = render_document(model)
    with CHECKLIST_PATH.open("w", encoding="utf-8", newline="\n") as handle:
        handle.write(text)
    print(
        "[remediation-checklist] built docs/template-remediation-checklist.md: "
        f"blocked={sum(model['bucket_counts'].values())} "
        f"buckets={model['bucket_counts']} cells={sum(model['bucket_error_cells'].values())}"
    )
    return 0


def check() -> int:
    model = build_model()
    expected = render_document(model).encode("utf-8")
    if not CHECKLIST_PATH.is_file():
        print(
            "[remediation-checklist] FAILED: docs/template-remediation-checklist.md 不存在，"
            "请先运行 build",
            file=sys.stderr,
        )
        return 1
    current = CHECKLIST_PATH.read_bytes().replace(b"\r\n", b"\n")
    if current != expected.replace(b"\r\n", b"\n"):
        print(
            "[remediation-checklist] FAILED: docs/template-remediation-checklist.md 与当前证据"
            "不一致或已陈旧；请重新运行 "
            "python -B scripts/render_remediation_checklist.py build",
            file=sys.stderr,
        )
        return 1
    print(
        "[remediation-checklist] check OK: "
        f"blocked={sum(model['bucket_counts'].values())} "
        f"buckets={model['bucket_counts']} cells={sum(model['bucket_error_cells'].values())}"
    )
    return 0


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=("build", "check"))
    args = parser.parse_args(argv)
    try:
        return build() if args.command == "build" else check()
    except (OSError, UnicodeError, ValueError, KeyError, TypeError) as exc:
        print(f"[remediation-checklist] FAILED: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
