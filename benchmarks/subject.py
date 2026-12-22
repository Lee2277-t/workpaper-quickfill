"""Only this adapter calls the system under test."""

import json
import os
import re
import subprocess
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from workpaper_quickfill import subjects
from workpaper_quickfill.excel_fill import _FillError

from .build_inputs import HERE, digest, workbook
from .evaluator import check_template, evaluate, require

TEMPLATES = Path(os.environ.get("WQF_TEMPLATE_ROOT",
    str(HERE.parent.parent / "templates-2024")))
VERIFIER = Path(os.environ.get("WORKPAPER_VERIFIER_HOME", HERE.parent.parent / "workpaper-verifier"))


def ledger(result, case, rows):
    source, expected = case["source"], case["expected"]
    sheet = workbook(source["kind"], rows).active
    try:
        if source["kind"] == "balance":
            key = (source["code"], None)
            data = subjects.balances(sheet, {key: source["name"]})[key]
            values = dict(zip(("opening", "debit", "credit", "closing"), data[1:]))
        else:
            values, stats = subjects.journals(sheet, set(source["codes"]),
                                              date.fromisoformat(source["periodEnd"]))
            result["stats"] = stats
            require(stats == expected.get("stats"), "journal counts")
    except _FillError as exc:
        rule = result.get("expectedBlock")
        message = {"rollforward_1cent": "期初加借方减贷方与期末不符",
                   "GL-014": "期初加借方减贷方与期末不符",
                   "period_upper_bound": "日期晚于目录期间截止日"}.get(rule)
        result["rejected"] = True
        if (message and exc.failure_type == "subject_invalid" and exc.exit_code == 2
                and message in exc.message):
            result["blocked"] = True
        raise
    require(not result.get("expectedBlock"), "invalid ledger accepted")
    evaluate(result, expected["values"], {k: Decimal(n) / 100 for k, n in values.items()})


def check_coverage(plan, case):
    mode = case["source"]["kind"]
    coverage = plan["coverage"]
    status = {c["key"]: c["status"] for c in coverage["checks"]}
    checks = {"balance": ["ledger_row_tieout"], "fields": ["source_cell_validity"],
              "journal": ["journal_code_scope", "period_upper_bound"]}
    require(coverage["mode"] == mode and all(status.get(k) == "passed"
            for k in ["template_fingerprint", "input_region"] + checks[mode]), "plan coverage")
    require(status.get("label_semantics") == "not_evaluated", "label scope")
    require(plan["subjectCode"] == case["id"] and plan["current"] == case["expected"].get("stats"),
            "subject or record count")


def check_plan(result, plan, case):
    expected = case["expected"]
    values = {}
    for job in plan["jobs"]:
        for row in job["plan"]:
            for c in row["cells"]:
                key = f"{job['sheet']}!{get_column_letter(c['col'] + 1)}{row['row'] + 1}"
                require(key not in values, f"duplicate {key}")
                require(c["text"] is isinstance(c["value"], str), f"wrong text flag {key}")
                values[key] = c["value"]
    require(plan["ok"] is True and len(values) == plan["cellCount"], "plan count")
    evaluate(result, expected["values"], values)
    totals = {f"{t['sheet']}!{t['addr']}": Decimal(t["cents"]) / 100 for t in plan["totals"]}
    require(len(totals) == len(plan["totals"]), "duplicate total")
    evaluate(result, expected["totals"], totals, metric="totals")
    check_coverage(plan, case)


def verify_excel(result, case, payload, output):
    fill, plan = payload["fill"], payload["plan"]
    errors = payload["failures"]
    result["failures"] = [f["type"] for f in errors]
    if not output.exists() and not fill["succeeded"] and not fill.get("writtenCells"):
        for error in errors:
            if error["type"].endswith(("_missing", "requires_windows")):
                raise FileNotFoundError(error["message"])
            com = re.search(r"80070520|80040154|80080005|80070005", error["message"], re.I)
            if error["type"] == "excel_expense_engine_failed" and com:
                raise FileNotFoundError("Excel COM 0x" + com[0])
    result["rejected"] = payload["passed"] is False
    result["counts"] = {k: fill.get(k) for k in ("plannedCells", "writtenCells", "verifiedCells",
                                                "verifiedTotals", "engineReportedErrorCount")}
    require(fill["attempted"] is True and fill["plannedCells"] == fill["writtenCells"]
            == len(case["expected"]["values"]), "Excel engine / written count")
    require(plan.get("totalChecks", 0) == fill.get("verifiedTotals", 0)
            == len(case["expected"]["totals"]), "verified totals")
    report, effective = payload["verification"], payload["verificationEffective"]
    require(report and effective and effective["exitCodeConsistent"] is True, "verifier missing")
    checks = report["checks"]
    required = ("formulaPreservation", "excelErrors", "sumRanges", "placeholders")
    require(all(checks[k]["checked"] is True for k in required), "unchecked verifier gate")
    result["checks"] = {k: checks[k]["passed"] for k in required}
    result["unchangedPlaceholders"] = effective["unchangedPlaceholderCount"]
    if result.get("expectedBlock") == "excel_error":
        # EI3 is a known-blocked template: the verifier must reject it for its
        # pre-existing template error/sum-range defects without installing output.
        # A formula-preservation failure would be a different, unacceptable fault.
        require(payload["exitCode"] == 1 and payload["passed"] is False and not output.exists()
                and fill["succeeded"] is False and effective["passed"] is False
                and "excel_verification_failed" in result["failures"]
                and checks["formulaPreservation"]["passed"] is True
                and checks["excelErrors"]["passed"] is False
                and fill["engineReportedErrorCount"] > 0
                and any(f["type"] == "excel_error" for f in report["failures"]),
                "expected Excel error gate missing")
        result["blocked"] = True
        raise ValueError("Excel errors rejected by verifier, no delivery")
    require(all(checks[k]["passed"] is True for k in ("formulaPreservation", "sumRanges"))
            and not effective["acceptedExistingErrors"] and not effective["formulaModifiedWarningCount"],
            "formula/sum gate or accepted errors")
    require(payload["exitCode"] == 0 and payload["passed"] is True and fill["succeeded"] is True
            and not errors and fill["verifiedCells"] == fill["plannedCells"]
            and effective["passed"] is True and checks["excelErrors"]["passed"] is True
            and fill["engineReportedErrorCount"] == 0 and output.is_file(), "delivery gate")
    result["outputSha256"] = digest(output)


def local(result, case, rows, folder):
    info, profile = case["template"], case["profile"]
    template = TEMPLATES / info["file"]
    result["step"] = "template"
    require(digest(template) == info["sha256"], "template SHA-256 mismatch")
    layout = subjects.describe(template)
    require(layout["code"] == case["id"] and layout["templateId"] == profile["templateId"]
            == info["sha256"][:12], "version mismatch")
    book = load_workbook(template, keep_links=False)
    try:
        check_template(book, layout, case)
    finally:
        book.close()
    result["step"] = "build_plan"
    data, profile_file, output = folder / "input.xlsx", folder / "profile.json", folder / "out.xlsx"
    workbook(case["source"]["kind"], rows).save(data)
    profile_file.write_text(json.dumps(profile, ensure_ascii=False), "utf8")
    result["inputSha256"] = digest(data)
    try:
        plan = subjects.build_plan(template, data, profile, profile["toc"])
    except _FillError:
        result["rejected"] = True
        raise
    check_plan(result, plan, case)
    dry = result["layer"] == "plan"
    result["step"] = "dry-run" if dry else "fill"
    cmd = [sys.executable, "-B", str(HERE.parent / "quickfill.py"), "fill", "--template", template,
           "--data", data, "--profile", profile_file, "--out", output]
    cmd += ["--dry-run"] if dry else ["--verifier", VERIFIER, "--cache-dir", folder / "cache"]
    proc = subprocess.run(cmd, capture_output=True, encoding="utf8", timeout=210,
                          env={**os.environ, "PYTHONUTF8": "1", "TMP": str(folder), "TEMP": str(folder),
                               "TMPDIR": str(folder)})
    result["exitCode"] = proc.returncode
    payload = json.loads(proc.stdout)
    require(payload["exitCode"] == proc.returncode and payload["kind"] == "subject", "CLI status")
    if dry:
        result["rejected"] = payload["passed"] is False
        require(proc.returncode == 0 and payload["passed"] is True and payload["dryRun"] is True
                and not payload["failures"] and payload["fill"]["attempted"] is False
                and not output.exists(), "dry run rejected or wrote output")
    else:
        verify_excel(result, case, payload, output)
    check_coverage(payload["plan"], case)
    require(payload["fill"]["plannedCells"] == len(case["expected"]["values"])
            and payload["plan"].get("totalChecks", 0) == len(case["expected"]["totals"]), "CLI counts")
    if "assessment" in payload:
        result["assessment"] = payload["assessment"]["status"]
        require(result["assessment"] == "clean", "assessment")
