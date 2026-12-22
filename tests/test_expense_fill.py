from __future__ import annotations

import copy
import json
import os
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from workpaper_quickfill.runner import run_process
from workpaper_quickfill.cli import build_parser, dispatch
from workpaper_quickfill.expense_fill import (
    _unchanged_placeholders,
    _jobs_need_row_edits,
    _evaluate_verification,
    _resolve_expense_home,
    _resolve_node,
    _resolve_powershell,
    _sanitize_verification,
    _sanitize_text,
    _verifier_exit_matches,
    fill_expense,
)

from _expense_fixture import build_hd_fixture, build_he_fixture


def _node_ready() -> bool:
    try:
        return bool(_resolve_node() and _resolve_expense_home())
    except Exception:
        return False


def _excel_end_to_end_ready() -> bool:
    if os.name != "nt" or not _node_ready():
        return False
    if _resolve_powershell() is None:
        return False
    try:
        from workpaper_quickfill.expense_fill import _discover_expense_tools

        _discover_expense_tools(None)
    except Exception:
        return False
    try:
        import winreg

        key = winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Excel.Application")
        winreg.CloseKey(key)
    except Exception:
        return False
    return True


NODE_REASON = "需要 Node.js 与底稿填充助手目录（expense-core.js）"
EXCEL_REASON = "需要 Windows + 桌面 Excel COM + workpaper-verifier 工具"


def _verification_checks(*, excel_errors: bool = True) -> dict:
    names = (
        "formulaPreservation",
        "vbaMacro",
        "excelErrors",
        "sumRanges",
        "placeholders",
        "staleYear",
        "cutoffTrailingDates",
        "tieout",
    )
    checks = {
        name: {"checked": True, "passed": True, "failureCount": 0} for name in names
    }
    checks["excelErrors"] = {
        "checked": True,
        "passed": excel_errors,
        "errorCount": 0 if excel_errors else 1,
    }
    return checks


BASELINE = {"明细!E30": "#NAME?"}


class ExpenseFillTests(unittest.TestCase):
    def test_placeholder_comparison_uses_full_text_and_location(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = build_he_fixture(root, clean=True)["template"]
            wb = load_workbook(template)
            prefix = "请填写" + "甲" * 90
            wb["目录"]["A20"] = prefix + "一"
            wb.save(template)
            output = root / "filled.xlsx"
            wb.save(output)
            raw = {
                "passed": False,
                "checks": _verification_checks(),
                "failures": [{"type": "placeholder_residual", "location": "目录!A20"}],
            }
            raw["checks"]["placeholders"] = {"checked": True, "passed": False, "hitCount": 1}
            same = _unchanged_placeholders(raw, template, output)
            self.assertTrue(_evaluate_verification(raw, [], {}, same)["passed"])
            self.assertFalse(_evaluate_verification(raw, [], {})["passed"])
            wb["目录"]["A20"] = prefix + "二"
            wb["目录"]["A21"] = prefix + "一"
            wb.save(output)
            raw["failures"].append({"type": "placeholder_residual", "location": "目录!A21"})
            raw["checks"]["placeholders"]["hitCount"] = 2
            changed = _unchanged_placeholders(raw, template, output)
            self.assertEqual(changed, set())
            self.assertFalse(_evaluate_verification(raw, [], {}, changed)["passed"])

    @unittest.skipUnless(_node_ready(), NODE_REASON)
    def test_hd_cli_plan_and_template_guards(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_hd_fixture(root)
            out = root / "out.xlsx"
            args = build_parser().parse_args([
                "fill", "--template", str(fx["template"]), "--data", str(fx["current"]),
                "--profile", str(fx["profile"]), "--out", str(out), "--dry-run",
            ])
            payload, code = dispatch(args)
            self.assertEqual(code, 0, payload["failures"])
            plan = payload["plan"]
            self.assertEqual(plan["subjectCode"], "6601")
            self.assertEqual(plan["jobSheets"], ["目录", "审定表", "月度明细表"])
            self.assertEqual(plan["current"]["closingSkipped"], 1)
            self.assertEqual([c["ok"] for c in plan["checks"]], [True, True])
            self.assertEqual(plan["cellCount"], 10)
            self.assertFalse(out.exists())
            for case in ("missing", "adjusted", "mismatch", "reversal"):
                with self.subTest(case=case):
                    fx = build_hd_fixture(root)
                    if case == "mismatch":
                        profile = fx["profile"]
                        profile.write_text(profile.read_text().replace("6601", "6602"))
                    elif case == "reversal":
                        wb = load_workbook(fx["current"])
                        wb.active["M3"] = 120
                        wb.save(fx["current"])
                    else:
                        wb = load_workbook(fx["template"])
                        if case == "missing":
                            del wb["月度明细表"]
                        else:
                            wb["审定表"]["D8"] = 10
                        wb.save(fx["template"])
                    payload, code = dispatch(args)
                    self.assertEqual(code, 2)
                    self.assertEqual(payload["failures"][0]["type"], "excel_expense_plan_failed")
                    self.assertFalse(out.exists())

    @unittest.skipUnless(_excel_end_to_end_ready(), EXCEL_REASON)
    def test_hd_fill_reconciles_months_prior_and_reversals(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_hd_fixture(root)
            before = fx["template"].read_bytes()
            out = root / "out.xlsx"
            result = fill_expense(
                template=fx["template"], data=fx["current"], profile=fx["profile"], out=out,
            )
            self.assertTrue(result["passed"], result["failures"])
            self.assertTrue(result["verification"]["passed"])
            self.assertEqual(result["fill"]["writtenCells"], 10)
            self.assertEqual(fx["template"].read_bytes(), before)
            wb = load_workbook(out, data_only=True)
            audit, monthly = wb["审定表"], wb["月度明细表"]
            self.assertEqual([audit[c].value for c in ("C7", "C8", "I8", "C31", "I31")],
                             [115, 150, 170, 265, 170])
            self.assertEqual([monthly[c].value for c in ("C5", "D5", "B6", "G6", "F17", "O15", "O17")],
                             [120, -5, "运输装卸费", 150, 170, 265, 170])


    @unittest.skipUnless(_excel_end_to_end_ready(), EXCEL_REASON)
    def test_hd_cutoff_error_stays_blocking_with_unchanged_placeholder(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_hd_fixture(root)
            wb = load_workbook(fx["template"])
            sheet = wb.create_sheet("销售费用截止测试")
            sheet["A16"] = "=NOSUCHFUNCTION(1)"
            sheet["A20"] = "请填写审计说明"
            wb.save(fx["template"])
            cfg = json.loads(fx["profile"].read_text("utf-8"))
            cfg["verify"] = {"allowExistingPlaceholders": True}
            fx["profile"].write_text(json.dumps(cfg), "utf-8")
            calculations = []

            def capture_batch(command):
                if "fill-batch" in command:
                    manifest = json.loads(Path(command[-1]).read_text("utf-8"))
                    calculations.extend(job.get("recalculate") for job in manifest["jobs"])
                return run_process(command)

            with patch("workpaper_quickfill.expense_fill.run_process", capture_batch):
                result = fill_expense(
                    template=fx["template"], data=fx["current"], profile=fx["profile"],
                    out=root / "out.xlsx",
                )
            self.assertEqual(calculations, ["full"])
            self.assertEqual(result["exitCode"], 1)
            effective = result["verificationEffective"]
            self.assertEqual(effective["unchangedPlaceholderCount"], 1)
            self.assertEqual(effective["remainingFailureCount"], 1)
            self.assertIn("excel_expense_hd_cutoff_function", [w["type"] for w in result["warnings"]])
            self.assertNotIn("请填写审计说明", json.dumps(result, ensure_ascii=False))

    @unittest.skipUnless(_node_ready(), NODE_REASON)
    def test_adapter_plan_has_jobs_but_no_raw_preview(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root)
            profile = json.loads(fx["profile"].read_text(encoding="utf-8"))
            home = _resolve_expense_home()
            assert home is not None
            request_path = root / "request.json"
            plan_path = root / "plan.json"
            request_path.write_text(
                json.dumps(
                    {
                        "templatePath": str(fx["template"]),
                        "currentPath": str(fx["current"]),
                        "priorPath": str(fx["prior"]),
                        "expectedSubject": "6602",
                        "toc": profile["toc"],
                        "overrides": profile["overrides"],
                        "expenseCorePath": str(home / "expense-core.js"),
                        "xlsxPath": str(home / "vendor" / "xlsx.full.min.js"),
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            adapter = (
                Path(__file__).resolve().parents[1]
                / "workpaper_quickfill"
                / "js"
                / "expense_adapter.cjs"
            )
            node = _resolve_node()
            self.assertIsNotNone(node)
            completed = subprocess.run(
                [
                    str(node),
                    str(adapter),
                    "--request",
                    str(request_path),
                    "--plan",
                    str(plan_path),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
            )
            self.assertEqual(completed.returncode, 0, msg=completed.stderr)
            plan = json.loads(plan_path.read_text(encoding="utf-8"))
            self.assertTrue(plan["ok"])
            self.assertEqual(plan["subjectCode"], "6602")
            self.assertEqual(
                [job["sheet"] for job in plan["jobs"]],
                ["目录", "管理费用审定表", "管理费用月明细表"],
            )
            self.assertGreater(plan["cellCount"], 0)
            self.assertEqual(plan["cellCount"], plan["previewCount"])
            self.assertNotIn("preview", plan)
            self.assertNotIn("mapping", plan)

    @unittest.skipUnless(_node_ready(), NODE_REASON)
    def test_dry_run_clean_plan_writes_nothing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root, clean=True)
            out = root / "out.xlsx"
            before = fx["template"].read_bytes()
            result = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=out,
                profile=fx["profile"],
                dry_run=True,
            )
            self.assertTrue(result["passed"], msg=result["failures"])
            self.assertEqual(result["exitCode"], 0)
            self.assertFalse(out.exists())
            self.assertEqual(result["fill"]["plannedCells"], result["plan"]["cellCount"])
            self.assertEqual(result["plan"]["current"]["records"], 1)
            self.assertIsNone(result["plan"]["prior"])
            self.assertEqual(result["verification"], None)
            self.assertEqual(result["assessment"]["status"], "clean")
            self.assertFalse(result["assessment"]["tied"])
            self.assertEqual(fx["template"].read_bytes(), before)

    @unittest.skipUnless(_node_ready(), NODE_REASON)
    def test_require_tie_assessment_for_expense_plan(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root, clean=True)
            result = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=root / "out.xlsx",
                profile=fx["profile"],
                dry_run=True,
                require_tie=True,
            )
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            assessment = result["assessment"]
            self.assertEqual(assessment["schema"], "wqf.assessment.v1")
            self.assertTrue(assessment["strict"])
            self.assertEqual(assessment["phase"], "plan")
            self.assertEqual(assessment["status"], "clean")
            self.assertFalse(assessment["tied"])
            self.assertTrue(assessment["consistent"])
            self.assertFalse((root / "out.xlsx").exists())

            profile = json.loads(fx["profile"].read_text(encoding="utf-8"))
            profile["verify"]["requireTie"] = True
            fx["profile"].write_text(
                json.dumps(profile, ensure_ascii=False), encoding="utf-8"
            )
            via_profile = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=root / "out.xlsx",
                profile=fx["profile"],
                dry_run=True,
            )
            self.assertTrue(via_profile["passed"], via_profile["failures"])
            self.assertTrue(via_profile["assessment"]["strict"])
            self.assertEqual(via_profile["assessment"]["status"], "clean")

    @unittest.skipUnless(_node_ready(), NODE_REASON)
    def test_unconfirmed_plan_blocks_by_default_and_can_be_allowed(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root)
            out = root / "out.xlsx"
            blocked = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=out,
                profile=fx["profile"],
                dry_run=True,
            )
            self.assertFalse(blocked["passed"])
            self.assertEqual(blocked["exitCode"], 2)
            self.assertTrue(
                any(
                    item["type"] == "excel_expense_unconfirmed_plan"
                    for item in blocked["failures"]
                ),
                msg=blocked["failures"],
            )
            self.assertIsNotNone(blocked["plan"])
            self.assertFalse(out.exists())
            text = json.dumps(blocked, ensure_ascii=False)
            for sensitive in ("示例科技有限公司", "25000", "15000"):
                self.assertNotIn(sensitive, text)

            allowed = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=out,
                profile=fx["profile"],
                dry_run=True,
                allow_expense_warnings=True,
            )
            self.assertTrue(allowed["passed"], msg=allowed["failures"])
            self.assertEqual(allowed["exitCode"], 0)
            self.assertIsNotNone(allowed["plan"]["prior"])
            self.assertTrue(
                any(
                    item["type"] == "excel_expense_checks_not_all_passed"
                    for item in allowed["warnings"]
                )
            )
            assessment = allowed["assessment"]
            self.assertEqual(assessment["status"], "clean")
            self.assertTrue(assessment["consistent"])
            accepted_steps = [
                step
                for step in assessment["steps"]
                if step["status"] == "failed" and step["accepted"]
            ]
            self.assertTrue(accepted_steps)
            self.assertTrue(
                all(
                    step["acceptedBy"] == "--allow-expense-warnings"
                    for step in accepted_steps
                )
            )
            self.assertFalse(out.exists())
            allowed_text = json.dumps(allowed, ensure_ascii=False)
            for sensitive in ("示例科技有限公司", "25000", "15000"):
                self.assertNotIn(sensitive, allowed_text)

    def test_profile_validation_rejects_bad_acceptance_and_subject(self) -> None:
        cases = [
            (
                {"verify": {"allowExistingPlaceholders": True, "allowPlaceholders": True}},
                "excel_expense_profile_invalid",
            ),
            (
                {"verify": {"acceptedExistingErrors": ["E30"]}},
                "excel_expense_profile_invalid",
            ),
            (
                {
                    "verify": {
                        "acceptedExistingErrors": [{"location": "明细!E30"}]
                    }
                },
                "excel_expense_profile_invalid",
            ),
            (
                {"subject": "6001"},
                "excel_expense_subject_unsupported",
            ),
            (
                {"kind": "cells"},
                "excel_expense_profile_kind_invalid",
            ),
        ]
        for mutation, expected in cases:
            with self.subTest(mutation=mutation), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                fx = build_he_fixture(root, clean=True)
                profile = json.loads(fx["profile"].read_text(encoding="utf-8"))
                profile.update(mutation)
                fx["profile"].write_text(
                    json.dumps(profile, ensure_ascii=False), encoding="utf-8"
                )
                result = fill_expense(
                    template=fx["template"],
                    data=fx["current"],
                    out=root / "out.xlsx",
                    profile=fx["profile"],
                    dry_run=True,
                )
                self.assertFalse(result["passed"])
                self.assertEqual(result["exitCode"], 2)
                self.assertTrue(
                    any(item["type"] == expected for item in result["failures"]),
                    msg=result["failures"],
                )

    def test_sum_range_diagnostics_expose_only_valid_coordinates(self):
        item = {"type": "sum_range_truncated", "location": "商誉!D9",
                "sumRange": "D10:D11", "missedRows": [12, 15],
                "formula": "=SUM(D10:D11)", "message": "金额 120.33"}
        raw = {"passed": False, "failures": [item],
               "checks": {"sumRanges": {"checked": True, "passed": False}}}
        safe = _sanitize_verification(raw)
        self.assertEqual(safe["failures"], [
            {"type": "sum_range_truncated", "location": "商誉!D9",
             "sumRange": "D10:D11", "missedRows": [12, 15]}])
        self.assertFalse(_evaluate_verification(raw, [], {})["passed"])
        self.assertIn("formula", item)

    def test_sum_range_diagnostics_drop_invalid_or_unrelated_details(self):
        for kind, span, rows in [
            ("placeholder_residual", "D10:D11", [12]),
            ("sum_range_truncated", "D10:D11 机密", [12, "金额"]),
            ("sum_range_truncated", "A1:B2", [True]),
            ("sum_range_truncated", "XFE1:XFE2", [3]),
            ("sum_range_truncated", "D1:D1048577", [1048577]),
            ("sum_range_truncated", {}, {"value": 12}),
        ]:
            with self.subTest(kind=kind, span=span):
                raw = {"failures": [{"type": kind, "sumRange": span, "missedRows": rows}]}
                self.assertEqual(_sanitize_verification(raw)["failures"], [{"type": kind}])

    def test_sanitizer_hides_bracket_content_and_pending_numbers(self) -> None:
        cleaned = _sanitize_text(
            "管理费用审定表!C8 已有内容「示例科技有限公司」与待写值 25000 不一致，未覆盖"
        )
        self.assertIn("「…」", cleaned)
        self.assertIn("待写值 …", cleaned)
        self.assertNotIn("示例科技有限公司", cleaned)
        self.assertNotIn("25000", cleaned)

    def test_verification_output_drops_values_messages_and_formula_text(self) -> None:
        raw = {
            "passed": False,
            "delivered": "out.xlsx",
            "template": "template.xlsx",
            "checks": {
                "recalc": {"passed": False, "detail": "示例科技有限公司 25000"},
                "excelErrors": {"checked": True, "passed": False, "errorCount": 1},
            },
            "failures": [
                {
                    "type": "placeholder_residual",
                    "location": "明细!A1",
                    "pattern": "占位符",
                    "value": "示例科技有限公司",
                    "message": "残留 25000",
                }
            ],
            "warnings": [
                {
                    "type": "formula_modified",
                    "location": "明细!B2",
                    "templateFormula": "=SUM(C2:D2)",
                    "deliveredFormula": "=C2+D2",
                    "message": "公式被改写",
                }
            ],
        }
        safe = _sanitize_verification(raw)
        text = json.dumps(safe, ensure_ascii=False)
        for sensitive in ("示例科技有限公司", "25000", "=C2+D2", "=SUM(C2:D2)", "detail", "message", "value"):
            self.assertNotIn(sensitive, text)
        self.assertTrue(safe["redacted"])
        self.assertEqual(safe["failures"][0]["location"], "明细!A1")
        self.assertEqual(safe["failures"][0]["pattern"], "占位符")
        self.assertEqual(safe["checks"]["excelErrors"]["errorCount"], 1)
        self.assertFalse(safe["passed"])

    @unittest.skipUnless(_node_ready(), NODE_REASON)
    def test_low_confidence_plan_does_not_leak_journal_item_names(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root, clean=True, with_low_confidence=True)
            out = root / "out.xlsx"
            result = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=out,
                profile=fx["profile"],
                dry_run=True,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertTrue(
                any(
                    item["type"] == "excel_expense_unconfirmed_plan"
                    for item in result["failures"]
                ),
                msg=result["failures"],
            )
            self.assertEqual(result["plan"]["uncertainMappings"], 1)
            self.assertFalse(out.exists())
            text = json.dumps(result, ensure_ascii=False)
            for sensitive in ("培训费", "外部培训", "新的工作表"):
                self.assertNotIn(sensitive, text)
            self.assertTrue(
                any("待确认归属：〔已隐藏〕" in item for item in result["plan"]["warnings"]),
                msg=result["plan"]["warnings"],
            )

            allowed = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=out,
                profile=fx["profile"],
                dry_run=True,
                allow_expense_warnings=True,
            )
            self.assertTrue(allowed["passed"], msg=allowed["failures"])
            self.assertEqual(allowed["exitCode"], 0)
            assessment = allowed["assessment"]
            self.assertEqual(assessment["status"], "clean")
            self.assertTrue(assessment["consistent"])
            uncertain = next(
                step
                for step in assessment["steps"]
                if step["id"] == "plan.expense.uncertainMappings"
            )
            self.assertEqual(uncertain["status"], "failed")
            self.assertTrue(uncertain["accepted"])
            self.assertEqual(uncertain["acceptedBy"], "--allow-expense-warnings")
            allowed_text = json.dumps(allowed, ensure_ascii=False)
            for sensitive in ("培训费", "外部培训", "新的工作表"):
                self.assertNotIn(sensitive, allowed_text)
            self.assertFalse(out.exists())

    def test_verification_acceptance_only_excuses_listed_excel_error(self) -> None:
        raw = {
            "passed": False,
            "checks": _verification_checks(excel_errors=False),
            "failures": [
                {"type": "excel_error", "location": "明细!E30", "errorValue": "#NAME?"}
            ],
            "warnings": [],
        }
        accepted = [{"location": "明细!e30", "errorValue": "#NAME?"}]
        for baseline in ({}, {"明细!E30": "#DIV/0!"}):
            self.assertFalse(_evaluate_verification(raw, accepted, baseline)["passed"])
        effective = _evaluate_verification(raw, accepted, BASELINE)
        self.assertTrue(effective["passed"])
        self.assertFalse(effective["rawPassed"])
        self.assertEqual(effective["remainingFailureCount"], 0)
        self.assertEqual(
            [item["location"] for item in effective["acceptedExistingErrors"]],
            ["明细!E30"],
        )
        self.assertEqual(effective["unusedAcceptedExistingErrors"], [])

        unaccepted = _evaluate_verification(raw, [], BASELINE)
        self.assertFalse(unaccepted["passed"])
        self.assertEqual(unaccepted["remainingFailureCount"], 1)

        extra_failure = copy.deepcopy(raw)
        extra_failure["failures"].append(
            {"type": "placeholder_residual", "location": "明细!A1"}
        )
        accepted = [{"location": "明细!E30", "errorValue": "#NAME?"}]
        mixed = _evaluate_verification(extra_failure, accepted, BASELINE)
        self.assertFalse(mixed["passed"])
        self.assertEqual(mixed["remainingFailureCount"], 1)

        unused = _evaluate_verification(
            raw,
            [
                {"location": "明细!E30", "errorValue": "#NAME?"},
                {"location": "明细!F31", "errorValue": "#NAME?"},
            ],
            BASELINE,
        )
        self.assertTrue(unused["passed"])
        self.assertEqual(unused["unusedAcceptedExistingErrors"], ["明细!F31"])

        wrong_value = _evaluate_verification(
            raw, [{"location": "明细!E30", "errorValue": "#DIV/0!"}], BASELINE
        )
        self.assertFalse(wrong_value["passed"])
        self.assertEqual(wrong_value["remainingFailureCount"], 1)
        self.assertEqual(wrong_value["unusedAcceptedExistingErrors"], ["明细!E30"])

        malformed_raw = copy.deepcopy(raw)
        malformed_raw["failures"].append("not-a-failure-record")
        malformed = _evaluate_verification(malformed_raw, accepted, BASELINE)
        self.assertFalse(malformed["passed"])
        self.assertEqual(malformed["malformedFailureCount"], 1)
        self.assertEqual(malformed["remainingFailureCount"], 0)

    def test_verification_hard_checks_are_never_excused(self) -> None:
        raw = {
            "passed": False,
            "checks": _verification_checks(excel_errors=False),
            "failures": [
                {"type": "excel_error", "location": "明细!E30", "errorValue": "#NAME?"}
            ],
            "warnings": [],
        }
        formula_check = copy.deepcopy(raw)
        formula_check["checks"]["formulaPreservation"]["passed"] = False
        accepted = [{"location": "明细!E30", "errorValue": "#NAME?"}]
        effective = _evaluate_verification(formula_check, accepted, BASELINE)
        self.assertFalse(effective["passed"])
        self.assertEqual(effective["hardCheckFailures"], ["formulaPreservation"])

        formula_rewrite = {
            "passed": True,
            "checks": _verification_checks(),
            "failures": [],
            "warnings": [{"type": "formula_modified", "location": "明细!B2"}],
        }
        effective = _evaluate_verification(formula_rewrite, [], BASELINE)
        self.assertFalse(effective["passed"])
        self.assertEqual(effective["formulaModifiedWarningCount"], 1)

        no_accept = _evaluate_verification(
            {
                "passed": False,
                "checks": _verification_checks(excel_errors=False),
                "failures": [],
                "warnings": [],
            },
            accepted,
            BASELINE,
        )
        self.assertFalse(no_accept["passed"])

    def test_row_edit_guard_and_verifier_exit_code_policy(self) -> None:
        self.assertFalse(_jobs_need_row_edits([{"sheet": "x", "plan": []}]))
        self.assertTrue(
            _jobs_need_row_edits(
                [{"sheet": "x", "plan": [], "insertCount": 1, "insertRow": 12}]
            )
        )
        self.assertTrue(
            _jobs_need_row_edits(
                [{"sheet": "x", "sheets": [{"sheet": "y", "deleteRows": [3]}]}]
            )
        )
        self.assertTrue(
            _verifier_exit_matches(0, True)
        )
        self.assertFalse(_verifier_exit_matches(0, False))
        self.assertTrue(_verifier_exit_matches(1, False))
        self.assertFalse(_verifier_exit_matches(1, True))
        self.assertFalse(_verifier_exit_matches(2, False))
        self.assertFalse(_verifier_exit_matches(2, True))

    @unittest.skipUnless(_node_ready(), NODE_REASON)
    def test_cli_dispatch_routes_expense_profile(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root, clean=True)
            out = root / "out.xlsx"
            parser = build_parser()
            args = parser.parse_args(
                [
                    "fill",
                    "--template",
                    str(fx["template"]),
                    "--data",
                    str(fx["current"]),
                    "--out",
                    str(out),
                    "--profile",
                    str(fx["profile"]),
                    "--dry-run",
                    "--set",
                    "company=另一示例有限公司",
                ]
            )
            payload, code = dispatch(args)
            self.assertEqual(payload["kind"], "expense")
            self.assertTrue(payload["passed"], msg=payload.get("failures"))
            self.assertEqual(code, 0)
            self.assertFalse(out.exists())

    @unittest.skipUnless(_excel_end_to_end_ready(), EXCEL_REASON)
    def test_full_fill_and_verification_on_clean_fixture(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root, clean=True)
            out = root / "out.xlsx"
            out.write_text("旧交付物", encoding="utf-8")
            before = {
                key: fx[key].read_bytes()
                for key in ("template", "current", "prior", "profile")
            }
            result = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=out,
                profile=fx["profile"],
                overwrite=True,
            )
            self.assertTrue(result["passed"], msg=result.get("failures"))
            self.assertEqual(result["exitCode"], 0)
            self.assertTrue(result["fill"]["succeeded"])
            self.assertEqual(
                result["fill"]["writtenCells"], result["plan"]["cellCount"]
            )
            self.assertTrue(result["verification"]["passed"])
            self.assertTrue(result["verificationEffective"]["passed"])
            self.assertTrue(result["verificationEffective"]["rawPassed"])
            self.assertTrue(out.is_file())
            for key, content in before.items():
                self.assertEqual(fx[key].read_bytes(), content, msg=key)
            wb = load_workbook(out, data_only=False)
            self.assertEqual(wb["目录"]["C2"].value, "示例科技有限公司")
            self.assertEqual(wb["管理费用审定表"]["C7"].value, 100)
            self.assertEqual(wb["管理费用审定表"]["B7"].value, "办公费")
            self.assertEqual(wb["管理费用月明细表"]["G7"].value, 100)
            self.assertEqual(
                wb["管理费用审定表"]["F7"].value,
                "=SUM(C7:E7)",
            )

    @unittest.skipUnless(_excel_end_to_end_ready(), EXCEL_REASON)
    def test_existing_template_error_is_excused_only_by_explicit_acceptance(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root, clean=True, with_existing_error=True)
            out = root / "out.xlsx"
            result = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=out,
                profile=fx["profile"],
            )
            self.assertTrue(result["passed"], msg=result.get("failures"))
            self.assertEqual(result["exitCode"], 0)
            self.assertTrue(result["fill"]["succeeded"])
            self.assertEqual(result["fill"]["plannedCells"], result["fill"]["writtenCells"])
            self.assertEqual(result["fill"]["writtenCells"], result["plan"]["cellCount"])
            self.assertTrue(result["verification"]["redacted"])
            self.assertFalse(result["verification"]["passed"])
            self.assertTrue(result["verificationEffective"]["passed"])
            self.assertFalse(result["verificationEffective"]["rawPassed"])
            self.assertEqual(
                result["verificationEffective"]["remainingFailureCount"], 0
            )
            self.assertEqual(
                [
                    item["location"]
                    for item in result["verificationEffective"]["acceptedExistingErrors"]
                ],
                ["细节性测试样本量确定及结果评估底稿!E30"],
            )
            self.assertEqual(
                [
                    (item["type"], item["location"])
                    for item in result["verification"]["failures"]
                ],
                [("excel_error", "细节性测试样本量确定及结果评估底稿!E30")],
            )
            self.assertTrue(out.is_file())

    @unittest.skipUnless(_excel_end_to_end_ready(), EXCEL_REASON)
    def test_signed_error_triggered_only_by_fill_is_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root, clean=True, with_existing_error=True)
            wb = load_workbook(fx["template"])
            wb.worksheets[-1]["E30"] = '=IF(管理费用审定表!C7>0,1/0,0)'
            wb.save(fx["template"])
            profile = fx["profile"]
            profile.write_text(profile.read_text("utf-8").replace("#NAME?", "#DIV/0!"), "utf-8")
            result = fill_expense(
                template=fx["template"], data=fx["current"], out=root / "out.xlsx",
                profile=profile,
            )
            self.assertEqual(result["exitCode"], 1, msg=result.get("failures"))
            self.assertEqual(result["verification"]["failures"][0]["errorValue"], "#DIV/0!")
            effective = result["verificationEffective"]
            self.assertFalse(effective["passed"])
            self.assertEqual(effective["acceptedExistingErrors"], [])
            self.assertEqual(effective["remainingFailureCount"], 1)

    @unittest.skipUnless(_excel_end_to_end_ready(), EXCEL_REASON)
    def test_no_verify_does_not_hide_engine_reported_errors(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root, clean=True, with_existing_error=True)
            out = root / "out.xlsx"
            result = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=out,
                profile=fx["profile"],
                verify=False,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 1)
            self.assertFalse(result["fill"]["succeeded"])
            self.assertGreater(result["fill"]["engineReportedErrorCount"], 0)
            self.assertTrue(
                any(
                    item["type"] == "excel_expense_engine_errors_present"
                    for item in result["failures"]
                ),
                msg=result["failures"],
            )
            self.assertIsNone(result["verification"])
            self.assertFalse(out.exists())

    @unittest.skipUnless(_excel_end_to_end_ready(), EXCEL_REASON)
    def test_require_tie_blocks_complete_without_audit_before_install(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = build_he_fixture(root, clean=True)
            out = root / "out.xlsx"
            out.write_text("旧交付物", encoding="utf-8")
            result = fill_expense(
                template=fx["template"],
                data=fx["current"],
                out=out,
                profile=fx["profile"],
                verify=False,
                require_tie=True,
                overwrite=True,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 1)
            self.assertEqual(out.read_text(encoding="utf-8"), "旧交付物")
            self.assertTrue(
                any(item["type"] == "excel_not_tied" for item in result["failures"]),
                msg=result["failures"],
            )
            assessment = result["assessment"]
            self.assertEqual(assessment["phase"], "complete")
            self.assertEqual(assessment["status"], "attention_required")
            self.assertTrue(assessment["strict"])
            self.assertFalse(assessment["tied"])
            step = next(
                step
                for step in assessment["steps"]
                if step["id"] == "verify.independentAudit"
            )
            self.assertEqual(step["status"], "not_evaluated")
            self.assertTrue(step["required"])


if __name__ == "__main__":
    unittest.main()
