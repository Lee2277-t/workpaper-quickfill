"""Run the additional template delivery cases using independent, synthetic expectations."""

import argparse
import copy
import json
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from benchmarks.build_inputs import digest, workbook
from benchmarks.subject import TEMPLATES
from scripts.delivery_evidence import validate_delivery
from scripts.render_subject_status import read_coverage
from workpaper_quickfill.batch_fill import fill_excel_batch
from workpaper_quickfill.expense_fill import fill_expense
from workpaper_quickfill.subjects import catalog

# Pin addresses and expected values independently of the generated plan.
FIELDS = {
    "EA5": ("函证1", 12, {"B": "模拟银行甲", "D": "000015", "H": 200.25}),
    "EJ": ("一年内到期的非流动资产审定表", 6, {"B": "模拟长期应收款", "F": 321.12}),
    "FK": ("审定表", 6, {"F": 1234.56, "G": 2.44}),
    "EY": ("商誉审定表", 7, {"B": "模拟资产组", "D": 120, "E": 15}),
    "HN": ("基本每股收益", 6, {"C": 125.25, "D": 97.12}),
    "JB": ("JB1询问被审计单位人员", 7, {"A": "模拟人员甲", "B": "模拟岗位"}),
    "JD": ("记录识别的重大错报风险", 7, {"B": "模拟事项", "D": "TEST-01"}),
    "JD6": ("披露2", 2, {"A": "模拟企业甲", "B": "模拟联营关系"}),
    "JD6-4": ("披露2", 2, {"A": "模拟企业乙", "B": "模拟关联关系"}),
    "JE": ("JE1持续经营能力评估调查表", 7, {"C": "否"}),
    "JG": ("JG1了解会计估计的流程", 9, {"A": "模拟部门", "B": "模拟人员乙"}),
    "JS": ("JS1 环境事项检查记录", 7, {"G": "TEST-02"}),
    "JU": ("披露1", 3, {"A": "模拟资产甲", "B": 126.32, "D": "模拟资产乙"}),
    "JV": ("JV1 债务重组检查表-债权人", 6, {"A": "模拟对手方", "B": 42.18}),
}
BALANCES = {
    "FI": ("应付股利审定表", "DEFG", 110),
    "FR": ("递延所得税负债审定表", "CDEF", 110),
    "KA": ("递延所得税资产明细审定表", "CDEF", 90),
}

# R11 P1 subject cases (I, EF new/old, EG new/old) are part of the default
# complete batch.  Their five records are stored in docs/delivery-batch.json,
# which now holds 22 records across 20 unique codes; --codes still selects a
# subset without changing the default batch.
R3_SUBJECTS = {
    "I": {
        "sheet": "审定表",
        "row": 8,
        "values": {"C": 1000, "F": 800},
        "toc": {"company": "模拟被审计单位", "periodEnd": "2024/12/31"},
        "readback": {
            "上期调整分录!A3": "财务报表截止日/期间：2024年度",
            "审定表!C8": 1000,
            "审定表!F8": 800,
        },
    },
    "EF": {
        "toc": {"company": "模拟被审计单位", "periodEnd": "2024/12/31"},
        "amounts": [100, 0, 30, 40, 90, 0],
        "entries": [
            {
                "sheet": "应收利息明细表",
                "row": 7,
                "balance": {"code": "9001", "name": "模拟科目"},
            },
            {"sheet": "应收利息检查表", "row": 13, "fields": {"D": "G3"}},
            {"sheet": "应收利息检查表", "row": 23, "fields": {"D": "H3"}},
        ],
        "expected": {
            "应收利息明细表!E7": 100,
            "应收利息明细表!F7": 30,
            "应收利息明细表!G7": 40,
            "应收利息检查表!D13": 30,
            "应收利息检查表!D23": 40,
            "目录!C2": "模拟被审计单位",
            "目录!F3": "2024/12/31",
        },
        "totals": {"应收利息明细表!H7": 90},
        "readback": {
            "应收利息检查表!F13": 0,
            "应收利息检查表!F23": 0,
        },
    },
    "EG": {
        "toc": {"company": "模拟被审计单位", "periodEnd": "2024/12/31"},
        "amounts": [100, 0, 30, 40, 90, 0],
        "entries": [
            {
                "sheet": "应收股利审定表",
                "row": 6,
                "balance": {"code": "9001", "name": "模拟科目"},
            },
            {"sheet": "应收股利检查表", "row": 13, "fields": {"D": "G3"}},
            {"sheet": "应收股利检查表", "row": 23, "fields": {"D": "H3"}},
        ],
        "expected": {
            "应收股利审定表!C6": 100,
            "应收股利审定表!D6": 30,
            "应收股利审定表!E6": 40,
            "应收股利检查表!D13": 30,
            "应收股利检查表!D23": 40,
            "目录!C2": "模拟被审计单位",
            "目录!F3": "2024/12/31",
        },
        "totals": {"应收股利审定表!F6": 90},
        "readback": {
            "应收股利检查表!F13": 0,
            "应收股利检查表!F23": 0,
        },
    },
}

# 17 earlier templates (14 FIELDS + 3 BALANCES) plus the 5 P1 templates above.
COMPLETE_BATCH_TEMPLATES = 22

_TOC_CELLS = {
    "company": ("目录", "C2"),
    "periodEnd": ("目录", "F3"),
    "preparer": ("目录", "C4"),
    "reviewer": ("目录", "F4"),
    "preparedDate": ("目录", "C5"),
    "reviewedDate": ("目录", "F5"),
}


def _case_toc(code):
    if code in R3_SUBJECTS:
        return dict(R3_SUBJECTS[code].get("toc") or {})
    for table in (FIELDS, BALANCES):
        spec = table.get(code)
        if isinstance(spec, tuple) and len(spec) > 3 and isinstance(spec[3], dict):
            return dict(spec[3])
    return {}


def fixture(code, *, toc=None):
    if code in FIELDS:
        spec = FIELDS[code]
        sheet, row, values = spec[:3]
        selected_toc = spec[3] if len(spec) > 3 else toc
        # Text numbers in FK must reach SUM as numeric amounts.
        source = ["1,234.56", "2.44"] if code == "FK" else list(values.values())
        book = workbook("fields", [source])
        fields = {col: f"{chr(65 + i)}1" for i, col in enumerate(values)}
        entry = {"sheet": sheet, "row": row, "fields": fields}
        expected = {col + str(row): v for col, v in values.items()}
        for field, value in (selected_toc or {}).items():
            toc_sheet, address = _TOC_CELLS[field]
            expected[f"{toc_sheet}!{address}"] = value
        return book, entry, expected, {}
    if code in R3_SUBJECTS:
        spec = R3_SUBJECTS[code]
        selected_toc = spec.get("toc") if toc is None else toc
        if "entries" in spec:
            book = workbook("balance", [["9001", "模拟科目", *spec["amounts"]]])
            entries = copy.deepcopy(spec["entries"])
            expected = copy.deepcopy(spec["expected"])
            totals = copy.deepcopy(spec["totals"])
            if selected_toc != spec.get("toc"):
                for toc_sheet, address in _TOC_CELLS.values():
                    expected.pop(f"{toc_sheet}!{address}", None)
                for field, value in (selected_toc or {}).items():
                    toc_sheet, address = _TOC_CELLS[field]
                    expected[f"{toc_sheet}!{address}"] = value
            return book, entries, expected, totals
        sheet, row, values = spec["sheet"], spec["row"], spec["values"]
        book = workbook("fields", [list(values.values())])
        fields = {col: f"{chr(65 + i)}1" for i, col in enumerate(values)}
        entry = {"sheet": sheet, "row": row, "fields": fields}
        expected = {col + str(row): v for col, v in values.items()}
        for field, value in (selected_toc or {}).items():
            toc_sheet, address = _TOC_CELLS[field]
            expected[f"{toc_sheet}!{address}"] = value
        return book, entry, expected, {}
    spec = BALANCES[code]
    sheet, cols, closing = spec[:3]
    selected_toc = spec[3] if len(spec) > 3 else toc
    amounts = [100, 0, 30, 40, 90, 0] if code == "KA" else [0, 100, 30, 40, 0, 110]
    book = workbook("balance", [["9001", "模拟科目", *amounts]])
    entry = {"sheet": sheet, "row": 6, "balance": {"code": "9001", "name": "模拟科目"}}
    expected = {col + "6": v for col, v in zip(cols[:3], [100, 30, 40])}
    totals = {cols[3] + "6": closing}
    for field, value in (selected_toc or {}).items():
        toc_sheet, address = _TOC_CELLS[field]
        expected[f"{toc_sheet}!{address}"] = value
    return book, entry, expected, totals


def _case_template(key, layout):
    code = layout["code"]
    template = (TEMPLATES / ("J 其他项目" if code.startswith("J") else "E-K 实质性底稿")
                / layout["name"])
    if not template.is_file():
        matches = list(TEMPLATES.rglob(layout["name"]))
        if len(matches) == 1:
            template = matches[0]
    if digest(template) != key:
        raise ValueError(f"{code} 模板版本不符")
    return template


def _prepare_case(key, layout, folder, *, check_digest=True, template=None):
    code = layout["code"]
    if template is None:
        template = _case_template(key, layout)
    elif check_digest and digest(template) != key:
        raise ValueError(f"{code} 模板版本不符")
    toc = _case_toc(code)
    book, entry, expected, totals = fixture(code, toc=toc or None)
    entries = [entry] if isinstance(entry, dict) else list(entry)
    profile = {"kind": "subject", "subject": code, "templateId": key[:12], "entries": entries,
               "verify": {"allowExistingPlaceholders": True}}
    if toc:
        profile["toc"] = toc
    data, config, out = folder / "input.xlsx", folder / "profile.json", folder / "out.xlsx"
    book.save(data)
    config.write_text(json.dumps(profile), "utf8")
    return {
        "template": template,
        "data": data,
        "config": config,
        "out": out,
        "entry": entry,
        "expected": expected,
        "totals": totals,
    }


def run(key, layout, folder, coverage, *, diagnostics=False):
    case = _prepare_case(key, layout, folder)
    payload = fill_expense(
        template=case["template"],
        data=case["data"],
        profile=case["config"],
        out=case["out"],
    )
    return _evaluate_case(
        key, layout, case, coverage, payload, diagnostics=diagnostics
    )


def _evaluate_case(
    key, layout, case, coverage, payload, *, diagnostics=False
):
    code = layout["code"]
    template = case["template"]
    out = case["out"]
    raw_entry = case["entry"]
    entries = [raw_entry] if isinstance(raw_entry, dict) else list(raw_entry)
    expected = case["expected"]
    totals = case["totals"]
    fill, effective = payload["fill"], payload.get("verificationEffective")
    if not effective or not effective["exitCodeConsistent"] or digest(template) != key:
        raise ValueError(f"{code} 验收未完成或模板变化 {payload['failures']}")
    checks = payload["verification"]["checks"]
    gates = ("formulaPreservation", "sumRanges", "excelErrors")
    if not all(checks[k]["checked"] is True for k in (*gates, "placeholders")):
        raise ValueError(f"{code} 未运行全部检查")
    if (fill["plannedCells"] != len(expected) or fill["succeeded"] is not payload["passed"]
            or fill["attempted"] is not True or effective["formulaModifiedWarningCount"]
            or fill["engineReportedErrorCount"] != 0):
        raise ValueError(f"{code} 实写计划、重算或公式检查异常")
    oracle = False
    if out.is_file():
        result = load_workbook(out, data_only=True, read_only=True, keep_links=False)
        try:
            target = {**expected, **totals}
            if code == "FK":
                target["I6"] = 1237
            target.update((R3_SUBJECTS.get(code) or {}).get("readback") or {})

            def cell_value(address):
                if "!" in address:
                    sheet_name, coordinate = address.rsplit("!", 1)
                else:
                    sheets = {
                        entry.get("sheet")
                        for entry in entries
                        if isinstance(entry, dict)
                    }
                    if len(sheets) != 1:
                        raise ValueError(f"{code} 回读地址缺少唯一工作表：{address}")
                    sheet_name, coordinate = sheets.pop(), address
                return result[sheet_name][coordinate].value

            oracle = all(
                cell_value(address) == value for address, value in target.items()
            )
        finally:
            result.close()
        if not oracle:
            raise ValueError(f"{code} 独立回读不符")
    record = {
        "templateSha256": key, "code": code, "attempted": True, "passed": payload["passed"],
        "exitCode": payload["exitCode"], "plannedCells": fill["plannedCells"],
        "writtenCells": fill["writtenCells"], "verifiedCells": fill.get("verifiedCells") or 0,
        "expectedTotals": len(totals), "verifiedTotals": fill.get("verifiedTotals", 0),
        "formulaCount": checks["formulaPreservation"]["templateFormulaCount"],
        "expectedFormulas": coverage[Path(layout["name"]).stem]["formulas"],
        "unchangedPlaceholders": effective["unchangedPlaceholderCount"],
        "acceptedErrors": len(effective["acceptedExistingErrors"]),
        "outputExists": out.is_file(), "oraclePassed": oracle,
        "checks": {**{k: checks[k]["passed"] for k in gates}, "effective": effective["passed"]},
        "failures": sorted({f["type"] for f in payload["failures"]}),
    }
    if diagnostics and not payload["passed"]:
        record["diagnostics"] = [
            {key: item[key] for key in ("type", "location", "sumRange", "missedRows") if key in item}
            for item in payload["verification"]["failures"]
            if item.get("type") in ("sum_range_truncated", "excel_error")
        ]
    return record


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", required=True, type=Path, help="New directory for sanitized records")
    codes = set(FIELDS) | set(BALANCES) | set(R3_SUBJECTS)
    parser.add_argument(
        "--codes",
        choices=sorted(codes),
        nargs="+",
        action="append",
        metavar="CODE",
        help="Only recheck these template codes (for example: --codes EY HN KA JE)",
    )
    parser.add_argument(
        "--batch",
        action="store_true",
        default=False,
        help="在单个 Excel 会话中批量填写，再用一次 verify-batch 批量审核",
    )
    args = parser.parse_args(argv)
    cases = [(k, v) for k, v in catalog().items()
             if v["code"] in FIELDS or v["code"] in BALANCES or v["code"] in R3_SUBJECTS]
    selected = args.codes is not None
    if selected:
        if len(args.codes) != 1:
            parser.error("--codes 只能指定一次")
        requested = args.codes[0]
        if len(set(requested)) != len(requested):
            parser.error("--codes 中科目编号重复")
        by_code = {}
        for key, layout in cases:
            by_code.setdefault(layout["code"], []).append((key, layout))
        for bucket in by_code.values():
            bucket.sort(key=lambda item: (item[1]["name"], item[0]))
        if not set(requested) <= set(by_code):
            raise ValueError("模板范围不匹配")
        cases = [item for code in requested for item in by_code[code]]
    else:
        wanted = set(codes)
        cases = [(key, layout) for key, layout in cases if layout["code"] in wanted]
        if len(cases) != COMPLETE_BATCH_TEMPLATES or {
            v["code"] for _, v in cases
        } != wanted:
            raise ValueError("模板范围不匹配")
    code_counts = {
        code: sum(1 for _, layout in cases if layout["code"] == code)
        for code in {layout["code"] for _, layout in cases}
    }

    def record_name(key, layout):
        code = layout["code"]
        if code_counts[code] == 1:
            return f"{code}.json"
        return f"{code}-{key[:12]}.json"

    errors, records = [], []
    if args.batch:
        prepared_templates = [
            (key, layout, _case_template(key, layout)) for key, layout in cases
        ]
        args.out.mkdir(parents=True, exist_ok=False)
        coverage = read_coverage()
        with TemporaryDirectory(dir=args.out) as tmp:
            root = Path(tmp)
            prepared = []
            for index, (key, layout, template) in enumerate(prepared_templates):
                folder = root / f"{index:04d}-{layout['code']}"
                folder.mkdir()
                case = _prepare_case(
                    key,
                    layout,
                    folder,
                    check_digest=False,
                    template=template,
                )
                prepared.append((key, layout, case))
            batch_jobs = [
                {
                    "template": str(case["template"]),
                    "data": str(case["data"]),
                    "out": str(case["out"]),
                    "profile": str(case["config"]),
                }
                for _, _, case in prepared
            ]
            batch_error = None
            batch_payload = None
            try:
                batch_payload = fill_excel_batch(batch_jobs)
            except Exception as exc:
                batch_error = exc
            batch_results = (
                batch_payload.get("results")
                if isinstance(batch_payload, dict)
                else None
            )
            for index, (key, layout, case) in enumerate(prepared):
                code = layout["code"]
                try:
                    if batch_error is not None:
                        raise batch_error
                    if (
                        not isinstance(batch_results, list)
                        or len(batch_results) != len(prepared)
                    ):
                        raise ValueError("fill-batch 未返回与任务数量一致的结果")
                    record = _evaluate_case(
                        key,
                        layout,
                        case,
                        coverage,
                        batch_results[index],
                        diagnostics=selected,
                    )
                    validate_delivery(key, layout, record)
                    records.append(record)
                    (args.out / record_name(key, layout)).write_text(
                        json.dumps(record, indent=2) + "\n", "utf8"
                    )
                    print(code, record["passed"], record["failures"], flush=True)
                except Exception as exc:
                    errors.append(code)
                    print(code, str(exc)[:250], flush=True)
    else:
        args.out.mkdir(parents=True, exist_ok=False)
        coverage = read_coverage()
        for key, layout in cases:
            code = layout["code"]
            try:
                with TemporaryDirectory(dir=args.out) as tmp:
                    record = run(key, layout, Path(tmp), coverage, diagnostics=selected)
                validate_delivery(key, layout, record)
                records.append(record)
                (args.out / record_name(key, layout)).write_text(
                    json.dumps(record, indent=2) + "\n", "utf8"
                )
                print(code, record["passed"], record["failures"], flush=True)
            except Exception as exc:
                errors.append(code)
                print(code, str(exc)[:250], flush=True)
    if errors:
        raise SystemExit(f"未取得完整证据 {errors}")
    records.sort(key=lambda r: (r["code"], r["templateSha256"]))
    evidence = "delivery-selection.json" if selected else "delivery-batch.json"
    (args.out / evidence).write_text(json.dumps(records, indent=2) + "\n", "utf8")
    passed = sum(r["passed"] for r in records)
    if selected:
        print(f"选取复验通过 {passed}/{len(records)}（{len(cases)} 项，非完整批次）")
    else:
        print(f"完整交付通过 {passed}/{len(records)}")


if __name__ == "__main__":
    main()
