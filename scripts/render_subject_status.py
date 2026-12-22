#!/usr/bin/env python3
"""Build and render the graded acceptance status for the 2024 subject templates.

Evidence sources (no template binaries are needed):
  * workpaper_quickfill/subject_layouts.json  - template key/code/name mapping
  * docs/subject-coverage.md                  - one synthetic sample per template
  * README.md                                 - the original four full-delivery runs
  * docs/delivery-batch.json                  - additional full-delivery checks

Commands:
    python -B scripts/render_subject_status.py build   # rebuild subject_acceptance.json
    python -B scripts/render_subject_status.py render  # rebuild docs/subject-acceptance.md
    python -B scripts/render_subject_status.py check   # fail when either output is stale

The JSON manifest is the single source of truth for status.  status is always
the highest acceptance layer reached; a zero recalculation-error count alone
never upgrades a template to full-passed.
"""

from __future__ import annotations

import argparse
import json
import re
from collections import Counter
from pathlib import Path

if __package__:
    from .delivery_evidence import validate_delivery
else:
    from delivery_evidence import validate_delivery

ROOT = Path(__file__).resolve().parents[1]
CATALOG_PATH = ROOT / "workpaper_quickfill" / "subject_layouts.json"
ACCEPTANCE_PATH = ROOT / "workpaper_quickfill" / "subject_acceptance.json"
COVERAGE_PATH = ROOT / "docs" / "subject-coverage.md"
ACCEPTANCE_DOC_PATH = ROOT / "docs" / "subject-acceptance.md"

EVIDENCE_DATE = "2026-12-20"
SAMPLE_EVIDENCE = "docs/subject-coverage.md"
DELIVERY_EVIDENCE = "README.md 全科目复验（2026-12-20）"
BATCH_EVIDENCE = "docs/delivery-batch.json"

STATUS_ORDER = ("full-passed", "blocked", "sample-written", "registered")
STATUS_DEFINITIONS = {
    "full-passed": (
        "已走完整交付流程（后台 Excel 完整重算、独立审核、逐格回读与公式保真检查）并全部通过。"
    ),
    "blocked": (
        "合成样本重算错误数大于 0，或完整交付流程被拦截；0 个重算错误不等于可交付，需逐份调查。"
    ),
    "sample-written": (
        "已完成一条合成样本的实写、回读、公式文本比对与重算，重算错误为 0，"
        "但未运行完整交付流程；不得据此交付。"
    ),
    "registered": "只在模板目录与版本指纹中登记，尚无实写样本或验收证据；保留给未来缺口。",
}

# First four runs recorded in README.md, before the separate 17-template batch.
FULL_DELIVERY = {
    "ET 固定资产清理.xlsx": {"attempted": True, "passed": True},
    "HC 税金及附加.xlsx": {"attempted": True, "passed": True},
    "JA 舞弊风险评估及应对.xlsx": {"attempted": True, "passed": True},
    "EI3 生产成本.xlsx": {
        "attempted": True,
        "passed": False,
        "note": "求和范围及 Excel 错误",
    },
}

SAMPLE_ONLY_ISSUE = "未运行完整交付流程；0 个重算错误不等于完整通过。"

# Fixed facts from the 2026-12-20 evidence.  build refuses to write a manifest
# that disagrees with any of them, so a parsing drift cannot silently change
# the published counts.
EXPECTED = {
    "total": 130,
    "statusCounts": {
        "full-passed": 23,
        "blocked": 107,
        "sample-written": 0,
        "registered": 0,
    },
    "sampleWritten": 130,
    "sampleReadbackCells": 316,
    "sampleFormulas": 123963,
    "filesWithErrors": 105,
    "filesWithoutErrors": 25,
    "deliveryAttempted": 26,
    "deliveryPassed": 23,
    "deliveryFailed": 3,
}

_COVERAGE_ROW = re.compile(
    r"^\| (?P<label>.+?) \| (?P<source>.+?) \| (?P<tables>\d+) \| (?P<cells>\d+) "
    r"\| (?P<formulas>[\d,]+) \| (?P<errors>\d+) \| (?P<hints>.+?) \|$"
)


def _die(message):
    raise SystemExit(message)


def read_coverage():
    """Parse the per-template sample table in docs/subject-coverage.md."""
    rows = {}
    for line in COVERAGE_PATH.read_text("utf8").splitlines():
        match = _COVERAGE_ROW.match(line)
        if not match:
            continue
        rows[match["label"]] = {
            "sourceType": match["source"],
            "registeredTables": int(match["tables"]),
            "readbackCells": int(match["cells"]),
            "formulas": int(match["formulas"].replace(",", "")),
            "recalcErrors": int(match["errors"]),
        }
    return rows


def summarize(templates):
    """Compute every published count from the per-template records."""
    records = list(templates.values())
    samples = [record["sample"] for record in records if record.get("sample")]
    deliveries = [
        record["fullDelivery"] for record in records if record.get("fullDelivery")
    ]
    return {
        "total": len(records),
        "statusCounts": {
            status: sum(1 for record in records if record["status"] == status)
            for status in STATUS_ORDER
        },
        "sampleWritten": sum(1 for record in records if record.get("sampleWritten")),
        "sampleReadbackCells": sum(sample["readbackCells"] for sample in samples),
        "sampleFormulas": sum(sample["formulas"] for sample in samples),
        "sampleRecalcErrors": {
            "filesWithErrors": sum(
                1 for sample in samples if sample["recalcErrors"] > 0
            ),
            "filesWithoutErrors": sum(
                1 for sample in samples if sample["recalcErrors"] == 0
            ),
        },
        "fullDelivery": {
            "attempted": len(deliveries),
            "passed": sum(1 for delivery in deliveries if delivery["passed"]),
            "failed": sum(1 for delivery in deliveries if not delivery["passed"]),
        },
    }


def check_expected(summary):
    problems = []
    if summary["total"] != EXPECTED["total"]:
        problems.append(f"total={summary['total']} != {EXPECTED['total']}")
    for status, count in EXPECTED["statusCounts"].items():
        if summary["statusCounts"].get(status) != count:
            problems.append(
                f"statusCounts[{status}]={summary['statusCounts'].get(status)} != {count}"
            )
    for field in ("sampleWritten", "sampleReadbackCells", "sampleFormulas"):
        if summary[field] != EXPECTED[field]:
            problems.append(f"{field}={summary[field]} != {EXPECTED[field]}")
    errors = summary["sampleRecalcErrors"]
    if errors["filesWithErrors"] != EXPECTED["filesWithErrors"]:
        problems.append(
            f"filesWithErrors={errors['filesWithErrors']} != {EXPECTED['filesWithErrors']}"
        )
    if errors["filesWithoutErrors"] != EXPECTED["filesWithoutErrors"]:
        problems.append(
            "filesWithoutErrors="
            f"{errors['filesWithoutErrors']} != {EXPECTED['filesWithoutErrors']}"
        )
    delivery = summary["fullDelivery"]
    if delivery["attempted"] != EXPECTED["deliveryAttempted"]:
        problems.append(
            f"delivery.attempted={delivery['attempted']} != {EXPECTED['deliveryAttempted']}"
        )
    if delivery["passed"] != EXPECTED["deliveryPassed"]:
        problems.append(
            f"delivery.passed={delivery['passed']} != {EXPECTED['deliveryPassed']}"
        )
    if delivery["failed"] != EXPECTED["deliveryFailed"]:
        problems.append(
            f"delivery.failed={delivery['failed']} != {EXPECTED['deliveryFailed']}"
        )
    if problems:
        _die("subject acceptance evidence disagrees with the fixed facts:\n  " + "\n  ".join(problems))


def read_batch(catalog, coverage):
    """Bind each additional delivery to one exact version and its historical sample."""
    pending = {
        key for key, item in catalog.items()
        if item["name"] not in FULL_DELIVERY and coverage[Path(item["name"]).stem]["recalcErrors"] == 0
    }
    records = json.loads((ROOT / BATCH_EVIDENCE).read_text("utf8"))
    if not isinstance(records, list):
        _die("delivery batch must be a list")
    batch = {}
    for record in records:
        key = record.get("templateSha256") if isinstance(record, dict) else None
        if not isinstance(key, str) or key not in pending:
            _die("unexpected or duplicate template in delivery batch")
        item = catalog[key]
        validate_delivery(key, item, record)
        if record["expectedFormulas"] != coverage[Path(item["name"]).stem]["formulas"]:
            _die(f"{item['code']}: formula count differs from original sample")
        pending.remove(key)
        batch[key] = record
    if pending:
        _die(f"incomplete batch, missing {len(pending)} delivery records")
    return batch


def build_manifest():
    catalog = json.loads(CATALOG_PATH.read_text("utf8"))
    coverage = read_coverage()
    if len(catalog) != EXPECTED["total"]:
        _die(f"subject_layouts.json has {len(catalog)} templates, expected {EXPECTED['total']}")
    labels = {item["name"][: -len(".xlsx")] for item in catalog.values()}
    if len(catalog) != len(labels):
        _die("subject_layouts.json names are not unique")
    if set(coverage) != labels:
        missing = sorted(labels - set(coverage))
        extra = sorted(set(coverage) - labels)
        _die(
            "subject-coverage.md does not match the catalog:\n"
            f"  missing: {missing}\n  extra: {extra}"
        )
    unknown_delivery = set(FULL_DELIVERY) - {item["name"] for item in catalog.values()}
    if unknown_delivery:
        _die(f"full-delivery evidence names not in catalog: {sorted(unknown_delivery)}")

    batch = read_batch(catalog, coverage)
    templates = {}
    for key, item in catalog.items():
        row = coverage[item["name"][: -len(".xlsx")]]
        delivery_spec = batch.get(key) or FULL_DELIVERY.get(item["name"])
        errors = row["recalcErrors"]
        if delivery_spec and delivery_spec["passed"]:
            status = "full-passed"
            if errors != 0:
                _die(f"{item['name']} has full-delivery pass but recalcErrors={errors}")
        elif delivery_spec or errors > 0:
            status = "blocked"
        else:
            status = "sample-written"

        delivery = None
        if delivery_spec:
            delivery = {
                "attempted": True,
                "passed": bool(delivery_spec["passed"]),
                "evidence": BATCH_EVIDENCE if key in batch else DELIVERY_EVIDENCE,
            }
            if key in batch:
                delivery["verifiedCells"] = delivery_spec["verifiedCells"]
                delivery["unchangedPlaceholders"] = delivery_spec["unchangedPlaceholders"]
                if not delivery["passed"]:
                    labels = {"sumRanges": "求和范围", "excelErrors": "Excel 错误",
                              "formulaPreservation": "公式保留"}
                    failed = [v for k, v in labels.items() if not delivery_spec["checks"][k]]
                    delivery["note"] = "、".join(failed or delivery_spec["failures"])
            if delivery_spec.get("note"):
                delivery["note"] = delivery_spec["note"]

        known_issues = []
        blocked_reason = None
        if status == "sample-written":
            known_issues.append(SAMPLE_ONLY_ISSUE)
        elif status == "blocked":
            if errors > 0:
                known_issues.append(
                    f"合成样本重算错误 {errors} 格（证据源未登记逐格位置，需逐份调查）。"
                )
                blocked_reason = f"合成样本重算错误 {errors} 格。"
            if delivery and not delivery["passed"]:
                note = delivery.get("note", "未记录原因")
                known_issues.append(f"完整交付被拦截：{note}。")
                reason = f"完整交付被拦截（{note}）"
                blocked_reason = (
                    f"{blocked_reason[:-1]}，且{reason}。" if blocked_reason else f"{reason}。"
                )

        templates[key] = {
            "templateId": key[:12],
            "code": item["code"],
            "name": item["name"],
            "status": status,
            "sampleWritten": True,
            "sample": row,
            "fullDelivery": delivery,
            "knownIssues": known_issues,
            "blockedReason": blocked_reason,
            "evidence": {
                "sample": SAMPLE_EVIDENCE,
                "delivery": BATCH_EVIDENCE if key in batch else ("README.md" if delivery else None),
                "date": EVIDENCE_DATE,
            },
        }

    summary = summarize(templates)
    check_expected(summary)
    return {
        "schemaVersion": 1,
        "evidenceDate": EVIDENCE_DATE,
        "description": (
            "2024 底稿模板分级验收状态，按最高验收层归类；"
            "0 个重算错误不等于完整通过。"
        ),
        "statusOrder": list(STATUS_ORDER),
        "statusDefinitions": dict(STATUS_DEFINITIONS),
        "sources": {
            "templates": "workpaper_quickfill/subject_layouts.json",
            "sampleEvidence": SAMPLE_EVIDENCE,
            "fullDeliveryEvidence": DELIVERY_EVIDENCE,
            "batchEvidence": BATCH_EVIDENCE,
            "humanList": "docs/subject-acceptance.md",
        },
        "summary": summary,
        "templates": templates,
    }


def _evidence_summary(record):
    sample = record.get("sample")
    if sample:
        text = (
            f"样本 {sample['sourceType']}，回读 {sample['readbackCells']} 格，"
            f"保留公式 {sample['formulas']:,}，重算错误 {sample['recalcErrors']}"
        )
    else:
        text = "无样本记录"
    delivery = record.get("fullDelivery")
    if delivery is None:
        text += "；未运行完整交付"
    elif delivery.get("passed"):
        text += "；完整交付通过"
        if "verifiedCells" in delivery:
            text += (f"，另验 {delivery['verifiedCells']} 格，"
                     f"保留原样占位符 {delivery['unchangedPlaceholders']} 处")
    else:
        note = delivery.get("note")
        text += "；完整交付被拦截" + (f"（{note}）" if note else "")
    return text.replace("|", "\\|")


def render_markdown(manifest):
    templates = manifest["templates"]
    summary = summarize(templates)
    if summary != manifest.get("summary"):
        _die(
            "subject_acceptance.json summary does not match its per-template records; "
            "run build first"
        )
    date = manifest.get("evidenceDate", EVIDENCE_DATE)
    definitions = manifest.get("statusDefinitions", {})
    counts = summary["statusCounts"]
    delivery = summary["fullDelivery"]

    passed_codes = [
        record["code"]
        for record in templates.values()
        if record.get("fullDelivery") and record["fullDelivery"]["passed"]
    ]
    failed_codes = [
        record["code"]
        for record in templates.values()
        if record.get("fullDelivery") and not record["fullDelivery"]["passed"]
    ]
    not_attempted = summary["total"] - delivery["attempted"]

    lines = [
        "# 2024 底稿模板分级验收状态",
        "",
        f"{date} · 人读清单。数据源为 `workpaper_quickfill/subject_acceptance.json`，"
        "由 `python -B scripts/render_subject_status.py render` 生成，请勿手工改表。",
        "",
        "> 本页按最高验收层展示每份模板。**0 个重算错误不等于完整通过**：sample-written "
        "只完成一条合成样本的写入与重算，未走完整交付流程；只有 full-passed 有完整交付"
        "通过记录。blocked、sample-written、registered 均不得直接交付。",
        "",
        "## 分级汇总",
        "",
        "| 状态 | 数量 | 定义 |",
        "|---|---:|---|",
    ]
    for status in STATUS_ORDER:
        lines.append(
            f"| {status} | {counts.get(status, 0)} | {definitions.get(status, '')} |"
        )
    lines.append(f"| 合计 | {summary['total']} | |")

    lines.extend(
        [
            "",
            "## 证据汇总",
            "",
            f"- 模板范围：{summary['total']} 个模板键与内容指纹，对应 2024 原版登记清单。",
            f"- 合成样本：{summary['sampleWritten']} 份各写入一条样本；回读 "
            f"{summary['sampleReadbackCells']} 格，保留公式 "
            f"{summary['sampleFormulas']:,} 个。",
            f"- 重算错误：{summary['sampleRecalcErrors']['filesWithErrors']} 份大于 0，"
            f"{summary['sampleRecalcErrors']['filesWithoutErrors']} 份为 0。",
            f"- 完整交付：尝试 {delivery['attempted']} 份，通过 {delivery['passed']} 份，"
            f"被拦截 {delivery['failed']} 份。",
            f"- 完整交付通过：{'、'.join(passed_codes) or '无'}；完整交付被拦截："
            f"{'、'.join(failed_codes) or '无'}；其余 {not_attempted} 份未运行完整交付流程。",
            "",
            f"## 逐份清单（{summary['total']} 行）",
            "",
            "| templateId | code | name | status | 证据摘要 |",
            "|---|---|---|---|---|",
        ]
    )
    for status in STATUS_ORDER:
        for record in templates.values():
            if record.get("status") != status:
                continue
            lines.append(
                f"| {record['templateId']} | {record['code']} | {record['name']} | "
                f"{record['status']} | {_evidence_summary(record)} |"
            )

    lines.extend(
        [
            "",
            "## 生成说明",
            "",
            "- 机器可读单一事实源：`workpaper_quickfill/subject_acceptance.json`。"
            "本页由 `python -B scripts/render_subject_status.py render` 生成。",
            "- 样本证据：`docs/subject-coverage.md`（2026-12-20）的逐份实写记录；"
            "首批完整交付记录见 `README.md`，追加的 22 份见 [交付证据](delivery-batch.json)。",
            "- 状态只按最高验收层记录；不要把 0 个重算错误（sample-written）当作完整通过，"
            "也不要为通过验收而预签认 Excel 错误。",
            "",
        ]
    )
    return "\n".join(lines)


def _json_text(manifest):
    return json.dumps(manifest, ensure_ascii=False, indent=2) + "\n"


def check_outputs():
    manifest = build_manifest()
    stale = []
    expected_json = _json_text(manifest)
    if not ACCEPTANCE_PATH.is_file() or ACCEPTANCE_PATH.read_text("utf8") != expected_json:
        stale.append(str(ACCEPTANCE_PATH.relative_to(ROOT)))
    expected_md = render_markdown(manifest)
    if not ACCEPTANCE_DOC_PATH.is_file() or ACCEPTANCE_DOC_PATH.read_text("utf8") != expected_md:
        stale.append(str(ACCEPTANCE_DOC_PATH.relative_to(ROOT)))
    if stale:
        print("stale: " + ", ".join(stale))
        return 1
    print(
        f"subject acceptance up to date: {manifest['summary']['total']} templates "
        f"({Counter(manifest['summary']['statusCounts'])})"
    )
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["build", "render", "check"])
    args = parser.parse_args(argv)
    if args.action == "build":
        manifest = build_manifest()
        ACCEPTANCE_PATH.write_text(_json_text(manifest), "utf8")
        print(
            f"wrote {ACCEPTANCE_PATH.relative_to(ROOT)}: "
            f"{manifest['summary']['total']} templates"
        )
        return 0
    if args.action == "render":
        if not ACCEPTANCE_PATH.is_file():
            _die(f"missing {ACCEPTANCE_PATH.relative_to(ROOT)}; run build first")
        manifest = json.loads(ACCEPTANCE_PATH.read_text("utf8"))
        ACCEPTANCE_DOC_PATH.write_text(render_markdown(manifest), "utf8")
        print(f"wrote {ACCEPTANCE_DOC_PATH.relative_to(ROOT)}")
        return 0
    return check_outputs()


if __name__ == "__main__":
    raise SystemExit(main())
