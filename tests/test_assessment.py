"""Pure unit tests for the fail-closed fill assessment."""

from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from workpaper_quickfill.assessment import (
    SCHEMA,
    build_assessment,
    strict_gate_failure,
    verdict,
)
from workpaper_quickfill.cli import build_parser, dispatch
from workpaper_quickfill.excel_fill import fill_excel


def _plan(*, period_accepted: bool = False, template_status: str = "passed") -> dict:
    return {
        "checks": [{"label": "模板版本和输入区匹配", "ok": True}],
        "coverage": {
            "scope": "plan",
            "mode": "balance",
            "selectedRows": 1,
            "tables": ["明细表"],
            "checks": [
                {"key": "template_fingerprint", "status": template_status},
                {"key": "input_region", "status": "passed"},
                {"key": "ledger_row_tieout", "status": "passed"},
                {
                    "key": "period_scope",
                    "status": "not_evaluated",
                    "accepted": period_accepted,
                    "acceptedBy": "confirm.periodEnd",
                },
                {"key": "label_semantics", "status": "not_evaluated"},
                {"key": "unselected_rows", "status": "not_evaluated"},
                {"key": "post_fill_recalculation", "status": "not_evaluated"},
            ],
        },
    }


def _verification_checks() -> dict:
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
    return {
        name: {"checked": True, "passed": True, "failureCount": 0}
        for name in names
    }


def _effective(**overrides) -> dict:
    value = {
        "passed": True,
        "remainingFailureCount": 0,
        "hardCheckFailures": [],
        "malformedFailureCount": 0,
        "formulaModifiedWarningCount": 0,
        "acceptedExistingErrors": [],
        "unchangedPlaceholderCount": 0,
        "exitCodeConsistent": True,
    }
    value.update(overrides)
    return value


def _dry_run(*, period_accepted: bool = False) -> dict:
    return {
        "kind": "subject",
        "dryRun": True,
        "passed": True,
        "exitCode": 0,
        "fill": {"attempted": False},
        "failures": [],
        "warnings": [],
        "plan": _plan(period_accepted=period_accepted),
    }


def _complete(
    *,
    period_accepted: bool = False,
    checks: dict | None = None,
    effective: dict | None = None,
    passed: bool = True,
    exit_code: int = 0,
    failures: list | None = None,
    warnings: list | None = None,
) -> dict:
    return {
        "kind": "subject",
        "dryRun": False,
        "passed": passed,
        "exitCode": exit_code,
        "fill": {"attempted": True},
        "failures": failures or [],
        "warnings": warnings or [],
        "plan": _plan(period_accepted=period_accepted),
        "verification": {
            "passed": passed,
            "checks": checks if checks is not None else _verification_checks(),
        },
        "verificationEffective": effective if effective is not None else _effective(),
    }


class AssessmentTests(unittest.TestCase):
    def test_plan_clean_is_not_tied_and_defers_recalculation(self):
        result = _dry_run()
        before = json.loads(json.dumps(result))
        assessment = build_assessment(result)
        self.assertEqual(assessment["schema"], SCHEMA)
        self.assertEqual(assessment["phase"], "plan")
        self.assertEqual(assessment["status"], "clean")
        self.assertFalse(assessment["tied"])
        self.assertTrue(assessment["consistent"])
        steps = {step["id"]: step for step in assessment["steps"]}
        deferred = steps["plan.subject.coverage.post_fill_recalculation"]
        self.assertEqual(deferred["status"], "deferred")
        self.assertFalse(deferred["required"])
        self.assertEqual(
            steps["plan.subject.coverage.period_scope"]["status"], "not_evaluated"
        )
        self.assertFalse(steps["plan.subject.coverage.period_scope"]["required"])
        self.assertEqual(result, before, "assessment must not mutate its input")

    def test_required_coverage_not_evaluated_is_partial(self):
        result = _dry_run()
        result["plan"] = _plan(template_status="not_evaluated")
        assessment = build_assessment(result)
        self.assertEqual(assessment["status"], "partial")
        self.assertFalse(assessment["tied"])
        step = next(
            step
            for step in assessment["steps"]
            if step["id"] == "plan.subject.coverage.template_fingerprint"
        )
        self.assertTrue(step["required"])
        self.assertEqual(step["status"], "not_evaluated")

    def test_strict_requires_b_class_confirmation(self):
        unaccepted = build_assessment(_dry_run(), strict=True)
        self.assertEqual(unaccepted["status"], "partial")
        self.assertTrue(strict_gate_failure(_dry_run(), unaccepted))
        accepted = build_assessment(_dry_run(period_accepted=True), strict=True)
        self.assertEqual(accepted["status"], "clean")
        self.assertFalse(strict_gate_failure(_dry_run(period_accepted=True), accepted))

    def test_only_b_class_coverage_acceptance_with_named_reviewer_counts(self):
        result = _dry_run()
        for item in result["plan"]["coverage"]["checks"]:
            if item["key"] == "template_fingerprint":
                item.update(status="not_evaluated", accepted=True, acceptedBy="override")
            if item["key"] == "period_scope":
                item["accepted"] = True
                item.pop("acceptedBy", None)
        assessment = build_assessment(result, strict=True)
        self.assertEqual(assessment["status"], "partial")
        steps = {step["id"]: step for step in assessment["steps"]}
        fingerprint = steps["plan.subject.coverage.template_fingerprint"]
        self.assertFalse(fingerprint["accepted"])
        self.assertTrue(fingerprint["required"])
        self.assertIn("accepted 未生效", fingerprint["detail"])
        period = steps["plan.subject.coverage.period_scope"]
        self.assertFalse(period["accepted"])
        self.assertTrue(period["required"])
        self.assertIn("accepted 未生效", period["detail"])

        failed = _dry_run(period_accepted=True)
        for item in failed["plan"]["coverage"]["checks"]:
            if item["key"] == "period_scope":
                item["status"] = "failed"
        failed_assessment = build_assessment(failed, strict=True)
        self.assertEqual(failed_assessment["status"], "attention_required")
        failed_period = next(
            step
            for step in failed_assessment["steps"]
            if step["id"] == "plan.subject.coverage.period_scope"
        )
        self.assertFalse(failed_period["accepted"])
        self.assertTrue(failed_period["required"])

        wrong_acceptor = _dry_run()
        for item in wrong_acceptor["plan"]["coverage"]["checks"]:
            if item["key"] == "period_scope":
                item.update(
                    status="not_evaluated",
                    accepted=True,
                    acceptedBy="someone.else",
                )
        wrong_assessment = build_assessment(wrong_acceptor, strict=True)
        self.assertEqual(wrong_assessment["status"], "partial")
        wrong_period = next(
            step
            for step in wrong_assessment["steps"]
            if step["id"] == "plan.subject.coverage.period_scope"
        )
        self.assertFalse(wrong_period["accepted"])
        self.assertTrue(wrong_period["required"])

    def test_subject_coverage_missing_expected_mode_keys_cannot_disappear(self):
        result = _dry_run()
        checks = result["plan"]["coverage"]["checks"]
        result["plan"]["coverage"]["checks"] = [
            item
            for item in checks
            if item["key"] not in ("ledger_row_tieout", "period_scope")
        ]
        strict = build_assessment(result, strict=True)
        self.assertEqual(strict["status"], "partial")
        steps = {step["id"]: step for step in strict["steps"]}
        ledger = steps["plan.subject.coverage.ledger_row_tieout"]
        self.assertEqual(ledger["status"], "not_evaluated")
        self.assertTrue(ledger["required"])
        period = steps["plan.subject.coverage.period_scope"]
        self.assertEqual(period["status"], "not_evaluated")
        self.assertTrue(period["required"])

        period_only = _dry_run()
        period_only["plan"]["coverage"]["checks"] = [
            item
            for item in period_only["plan"]["coverage"]["checks"]
            if item["key"] != "period_scope"
        ]
        relaxed = build_assessment(period_only, strict=False)
        self.assertEqual(relaxed["status"], "clean")
        relaxed_period = next(
            step
            for step in relaxed["steps"]
            if step["id"] == "plan.subject.coverage.period_scope"
        )
        self.assertFalse(relaxed_period["required"])

    def test_allow_expense_warnings_accepts_plan_failures_without_calling_them_passed(self):
        result = {
            "kind": "expense",
            "dryRun": True,
            "passed": True,
            "exitCode": 0,
            "fill": {"attempted": False},
            "failures": [],
            "warnings": [
                {"type": "excel_expense_checks_not_all_passed"},
                {"type": "excel_expense_uncertain_mappings"},
            ],
            "plan": {
                "checks": [{"label": "金额合计", "ok": False}],
                "uncertainMappings": 1,
            },
        }
        assessment = build_assessment(result, strict=True)
        self.assertEqual(assessment["status"], "clean")
        self.assertTrue(assessment["consistent"])
        steps = {step["id"]: step for step in assessment["steps"]}
        failed_check = steps["plan.expense.check.0"]
        self.assertEqual(failed_check["status"], "failed")
        self.assertTrue(failed_check["accepted"])
        self.assertEqual(failed_check["acceptedBy"], "--allow-expense-warnings")
        uncertain = steps["plan.expense.uncertainMappings"]
        self.assertEqual(uncertain["status"], "failed")
        self.assertTrue(uncertain["accepted"])
        self.assertEqual(len(assessment["exceptions"]), 2)

        result["warnings"] = []
        refused = build_assessment(result, strict=True)
        self.assertEqual(refused["status"], "attention_required")
        self.assertFalse(refused["consistent"])
        refused_steps = {step["id"]: step for step in refused["steps"]}
        self.assertFalse(refused_steps["plan.expense.check.0"]["accepted"])
        self.assertFalse(refused_steps["plan.expense.uncertainMappings"]["accepted"])

    def test_failed_verification_check_is_attention_required(self):
        checks = _verification_checks()
        checks["formulaPreservation"] = {
            "checked": True,
            "passed": False,
            "failureCount": 1,
        }
        result = _complete(
            checks=checks,
            effective=_effective(passed=False, remainingFailureCount=1),
            passed=False,
            exit_code=1,
            failures=[
                {
                    "type": "excel_verification_failed",
                    "message": "SECRET customer text should not leak",
                }
            ],
        )
        assessment = build_assessment(result)
        self.assertEqual(assessment["status"], "attention_required")
        self.assertFalse(assessment["tied"])
        self.assertIn(
            "verify.formulaPreservation",
            [item["id"] for item in assessment["exceptions"]],
        )
        self.assertNotIn("SECRET", json.dumps(assessment, ensure_ascii=False))

    def test_missing_required_verification_check_is_not_clean(self):
        checks = _verification_checks()
        del checks["formulaPreservation"]
        miniature = _complete(checks=checks)
        assessment = build_assessment(miniature)
        self.assertEqual(assessment["status"], "partial")
        step = next(
            step
            for step in assessment["steps"]
            if step["id"] == "verify.formulaPreservation"
        )
        self.assertTrue(step["required"])
        self.assertEqual(step["status"], "not_evaluated")
        self.assertFalse(assessment["tied"])
        self.assertFalse(assessment["consistent"])

    def test_missing_independent_audit_is_not_clean(self):
        result = _complete()
        result["verification"] = None
        result["verificationEffective"] = None
        assessment = build_assessment(result)
        self.assertEqual(assessment["status"], "partial")
        step = next(
            step
            for step in assessment["steps"]
            if step["id"] == "verify.independentAudit"
        )
        self.assertTrue(step["required"])
        self.assertFalse(assessment["tied"])

    def test_effective_without_a_report_is_an_error(self):
        result = _dry_run()
        result["verificationEffective"] = _effective(passed=True)
        assessment = build_assessment(result)
        self.assertEqual(assessment["status"], "degraded")
        step = next(
            step
            for step in assessment["steps"]
            if step["id"] == "verify.effective"
        )
        self.assertEqual(step["status"], "error")
        self.assertTrue(step["required"])

    def test_verification_requires_readable_effective_and_raw_verdict(self):
        missing_effective = _complete()
        missing_effective["verificationEffective"] = None
        assessment = build_assessment(missing_effective)
        self.assertEqual(assessment["status"], "degraded")
        self.assertFalse(assessment["tied"])
        step = next(
            step
            for step in assessment["steps"]
            if step["id"] == "verify.effective"
        )
        self.assertEqual(step["status"], "error")
        self.assertTrue(step["required"])

        missing_verdict = _complete()
        del missing_verdict["verification"]["passed"]
        assessment = build_assessment(missing_verdict)
        self.assertEqual(assessment["status"], "degraded")
        self.assertFalse(assessment["tied"])
        step = next(
            step
            for step in assessment["steps"]
            if step["id"] == "verify.outcome"
        )
        self.assertEqual(step["status"], "error")
        self.assertTrue(step["required"])

    def test_effective_cannot_claim_pass_while_reporting_anomalies(self):
        anomalies = (
            {"malformedFailureCount": 1},
            {"exitCodeConsistent": False},
            {"hardCheckFailures": ["excelErrors"]},
            {"remainingFailureCount": 1},
            {"formulaModifiedWarningCount": 1},
            {"passed": "true"},
            {"exitCodeConsistent": "false"},
            {"hardCheckFailures": "oops"},
            {"remainingFailureCount": "1"},
            {"malformedFailureCount": "1"},
            {"formulaModifiedWarningCount": "1"},
        )
        for extra in anomalies:
            with self.subTest(extra=extra):
                result = _complete(effective=_effective(**extra))
                assessment = build_assessment(result)
                self.assertEqual(assessment["status"], "degraded")
                step = next(
                    step
                    for step in assessment["steps"]
                    if step["id"] == "verify.effective"
                )
                self.assertEqual(step["status"], "error")

    def test_unknown_coverage_status_degrades(self):
        result = _dry_run()
        result["plan"] = _plan(template_status="mystery")
        assessment = build_assessment(result)
        self.assertEqual(assessment["status"], "degraded")
        self.assertTrue(
            any(
                step["id"] == "plan.subject.coverage.template_fingerprint"
                and step["status"] == "error"
                for step in assessment["steps"]
            )
        )

    def test_unknown_failure_type_is_high_and_messages_do_not_leak(self):
        result = _dry_run()
        result.update(
            {
                "passed": False,
                "exitCode": 1,
                "failures": [
                    {"type": "mystery_failure", "message": "SECRET value"}
                ],
            }
        )
        assessment = build_assessment(result)
        step = next(
            step for step in assessment["steps"] if step["id"] == "result.failures"
        )
        self.assertEqual(step["status"], "failed")
        self.assertEqual(step["severity"], "high")
        self.assertNotIn("SECRET", json.dumps(assessment, ensure_ascii=False))

    def test_accepted_existing_error_stays_visible_but_can_tie(self):
        checks = _verification_checks()
        checks["excelErrors"] = {
            "checked": True,
            "passed": False,
            "errorCount": 1,
        }
        result = _complete(
            checks=checks,
            effective=_effective(
                acceptedExistingErrors=[
                    {"location": "明细!E30", "errorValue": "#NAME?"}
                ]
            ),
            passed=True,
            exit_code=0,
        )
        result["verification"]["passed"] = False
        assessment = build_assessment(result)
        self.assertEqual(assessment["status"], "clean")
        self.assertTrue(assessment["tied"])
        step = next(
            step for step in assessment["steps"] if step["id"] == "verify.excelErrors"
        )
        self.assertEqual(step["status"], "failed")
        self.assertTrue(step["accepted"])
        self.assertEqual(
            step["acceptedBy"], "profile.verify.acceptedExistingErrors"
        )

    def test_placeholder_skip_is_required_unresolved(self):
        checks = _verification_checks()
        del checks["placeholders"]
        result = _complete(
            checks=checks,
            warnings=[
                {
                    "type": "excel_expense_placeholders_skipped",
                    "message": "已按配置跳过全部占位符检查。",
                }
            ],
        )
        assessment = build_assessment(result)
        self.assertEqual(assessment["status"], "partial")
        step = next(
            step for step in assessment["steps"] if step["id"] == "verify.placeholders"
        )
        self.assertEqual(step["status"], "skipped")
        self.assertTrue(step["required"])
        self.assertFalse(step["accepted"])

    def test_passed_false_with_all_steps_passing_records_consistency_finding(self):
        result = _dry_run()
        result["passed"] = False
        result["exitCode"] = 1
        assessment = build_assessment(result)
        self.assertEqual(assessment["status"], "attention_required")
        self.assertFalse(assessment["consistent"])
        self.assertIsNotNone(assessment["consistencyFinding"])
        self.assertTrue(
            any(
                step["id"] == "assessment.consistency"
                and step["status"] == "failed"
                for step in assessment["steps"]
            )
        )

    def test_passed_true_with_failure_is_inconsistent(self):
        result = _complete()
        result["failures"] = [{"type": "excel_verification_failed"}]
        assessment = build_assessment(result)
        self.assertEqual(assessment["status"], "attention_required")
        self.assertFalse(assessment["tied"])
        self.assertFalse(assessment["consistent"])

    def test_passed_and_exit_code_pairs_must_be_consistent(self):
        checks = _verification_checks()
        checks["formulaPreservation"] = {
            "checked": True,
            "passed": False,
            "failureCount": 1,
        }
        false_pass_exit_zero = _complete(
            checks=checks,
            effective=_effective(passed=False, remainingFailureCount=1),
            passed=False,
            exit_code=0,
            failures=[{"type": "excel_verification_failed"}],
        )
        assessment = build_assessment(false_pass_exit_zero)
        self.assertEqual(assessment["status"], "attention_required")
        self.assertFalse(assessment["consistent"])
        self.assertIn("exitCode", assessment["consistencyFinding"])

        missing_exit = _complete()
        missing_exit["exitCode"] = None
        assessment = build_assessment(missing_exit)
        self.assertEqual(assessment["status"], "attention_required")
        self.assertFalse(assessment["consistent"])
        self.assertIn("exitCode", assessment["consistencyFinding"])
        self.assertFalse(assessment["tied"])
        self.assertTrue(
            any(
                step["id"] == "assessment.consistency"
                and step["status"] == "failed"
                for step in assessment["steps"]
            )
        )

    def test_strict_gate_only_upgrades_clean_exit_zero_passes(self):
        assessment = {
            "strict": True,
            "status": "partial",
            "tied": False,
        }
        passing = {"passed": True, "exitCode": 0}
        self.assertTrue(strict_gate_failure(passing, assessment))
        self.assertFalse(
            strict_gate_failure(passing, {**assessment, "status": "clean"})
        )
        self.assertFalse(
            strict_gate_failure({"passed": False, "exitCode": 1}, assessment)
        )
        self.assertFalse(
            strict_gate_failure({"passed": True, "exitCode": 2}, assessment)
        )
        self.assertFalse(
            strict_gate_failure(passing, {**assessment, "strict": False})
        )
        self.assertEqual(verdict({**assessment, "status": "clean"}), 0)
        self.assertEqual(verdict(assessment), 1)

    def test_malformed_plan_sections_keep_error_text_and_order(self):
        result = {
            "kind": "subject",
            "dryRun": True,
            "passed": True,
            "exitCode": 0,
            "fill": {"attempted": False},
            "failures": [],
            "warnings": [],
            "plan": {
                "checks": "not-a-list",
                "uncertainMappings": 2,
                "coverage": {"mode": "balance", "checks": "not-a-list"},
            },
        }
        assessment = build_assessment(result, strict=True)
        steps = assessment["steps"]
        self.assertEqual(
            [step["id"] for step in steps],
            [
                "plan.subject.checks",
                "plan.subject.uncertainMappings",
                "plan.subject.coverage",
            ],
        )
        self.assertEqual(steps[0]["detail"], "计划自检不是数组。")
        self.assertEqual(steps[0]["status"], "error")
        self.assertEqual(steps[1]["status"], "failed")
        self.assertFalse(steps[1]["accepted"])
        self.assertEqual(steps[2]["detail"], "计划 coverage.checks 不是数组。")
        self.assertEqual(assessment["status"], "degraded")

    def test_extra_verification_checks_keep_report_order(self):
        checks = _verification_checks()
        checks["zeta"] = {"checked": True, "passed": True}
        checks["alpha"] = {"checked": True, "passed": True}
        assessment = build_assessment(_complete(checks=checks))
        verify_ids = [
            step["id"]
            for step in assessment["steps"]
            if step["id"].startswith("verify.")
        ]
        self.assertEqual(
            verify_ids,
            [
                "verify.formulaPreservation",
                "verify.excelErrors",
                "verify.sumRanges",
                "verify.placeholders",
                "verify.vbaMacro",
                "verify.staleYear",
                "verify.cutoffTrailingDates",
                "verify.tieout",
                "verify.zeta",
                "verify.alpha",
            ],
        )
        extra = next(
            step for step in assessment["steps"] if step["id"] == "verify.zeta"
        )
        self.assertFalse(extra["required"])
        self.assertIsNone(extra["severity"])
        self.assertEqual(assessment["status"], "clean")

    def test_cli_flag_and_non_subject_rejection(self):
        args = build_parser().parse_args(
            [
                "fill",
                "--template",
                "t.xlsx",
                "--data",
                "d.xlsx",
                "--out",
                "o.xlsx",
                "--profile",
                "p.json",
                "--require-tie",
            ]
        )
        self.assertTrue(args.require_tie)

        word_args = build_parser().parse_args(
            [
                "fill",
                "--template",
                "t.docx",
                "--data",
                "d.xlsx",
                "--out",
                "o",
                "--require-tie",
            ]
        )
        payload, code = dispatch(word_args)
        self.assertEqual(code, 2)
        self.assertFalse(payload["passed"])
        self.assertEqual(
            payload["failures"][0]["type"], "require_tie_unsupported"
        )

    def test_cells_profile_rejects_require_tie_before_reading_workbooks(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "t.xlsx"
            data = root / "d.xlsx"
            profile = root / "p.json"
            template.write_bytes(b"not an xlsx")
            data.write_bytes(b"not an xlsx")
            profile.write_text(
                json.dumps(
                    {
                        "kind": "cells",
                        "fixed": [{"sheet": "S", "cell": "A1", "value": "x"}],
                    }
                ),
                encoding="utf-8",
            )
            result = fill_excel(
                template=template,
                data=data,
                out=root / "out.xlsx",
                profile=profile,
                dry_run=True,
                require_tie=True,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertEqual(
                result["failures"][0]["type"], "require_tie_unsupported"
            )

            profile.write_text(
                json.dumps(
                    {
                        "kind": "cells",
                        "fixed": [{"sheet": "S", "cell": "A1", "value": "x"}],
                        "verify": {"requireTie": True},
                    }
                ),
                encoding="utf-8",
            )
            profile_flag = fill_excel(
                template=template,
                data=data,
                out=root / "out.xlsx",
                profile=profile,
                dry_run=True,
            )
            self.assertFalse(profile_flag["passed"])
            self.assertEqual(profile_flag["exitCode"], 2)
            self.assertEqual(
                profile_flag["failures"][0]["type"], "require_tie_unsupported"
            )


if __name__ == "__main__":
    unittest.main()
