"""Agent reports must preserve audit decisions and hide plan/engine details."""

import copy
import json
import unittest

from workpaper_quickfill.batch_summary import summarize_batch


def _result(**changes):
    return {
        "kind": "subject", "passed": True, "exitCode": 0,
        "template": "FG.xlsx", "out": "out.xlsx", "data": "PRIVATE-source.xlsx",
        "profile": "PRIVATE-profile.json", "verificationCommand": ["PRIVATE-command"],
        "fill": {"attempted": True, "succeeded": True, "plannedCells": 3,
                 "writtenCells": 3, "engineStdoutTail": "PRIVATE-log"},
        "plan": {"subjectCode": "FG", "jobs": ["PRIVATE-amount"],
                 "warnings": ["请核对主体及期间。"]},
        "verification": {"passed": True, "checks": {
            "formulaPreservation": {"checked": True, "passed": True, "formula": "PRIVATE-formula"},
        }},
        "verificationEffective": {"passed": True, "rawPassed": True},
        "assessment": {
            "scope": "subject", "phase": "complete", "status": "clean",
            "consistent": True, "strict": False, "tied": True, "steps": ["PRIVATE-step"],
            "counts": {"requiredUnresolved": 0}, "exceptions": [],
            "notEvaluated": [{"id": "period_scope", "reason": "请核实报表日。"}],
        },
        "failures": [], "warnings": [], **changes,
    }


class BatchSummaryTests(unittest.TestCase):
    def test_order_common_details_and_plan_warnings(self):
        original = {"passed": True, "total": 2, "results": [_result(), _result(out="2.xlsx")]}
        before = copy.deepcopy(original)
        summary = summarize_batch(original)
        self.assertEqual(original, before)
        self.assertNotIn("PRIVATE", json.dumps(summary))
        self.assertTrue(summary["passed"])
        self.assertEqual(summary["total"], 2)
        for i, result in enumerate(summary["results"]):
            source = original["results"][i]
            self.assertEqual((result["index"], result["out"]), (i, source["out"]))
            self.assertEqual(result["subject"], "FG")
            self.assertEqual(result["planWarnings"], source["plan"]["warnings"])
            self.assertEqual(result["fill"]["writtenCells"], 3)
            self.assertTrue(result["verification"]["checks"]["formulaPreservation"]["passed"])
            assessment = result["assessment"].copy()
            assessment.update(summary[assessment.pop("detailsRef")])
            self.assertEqual(assessment, {k: v for k, v in source["assessment"].items() if k != "steps"})

    def test_different_scope_or_counts_stay_local(self):
        for key, value in (("notEvaluated", []), ("counts", {"requiredUnresolved": 1})):
            jobs = [_result(), _result()]
            jobs[1]["assessment"][key] = value
            summary = summarize_batch({"results": jobs})
            self.assertNotIn("commonAssessment", summary)
            for item, source in zip(summary["results"], jobs):
                self.assertEqual(item["assessment"][key], source["assessment"][key])

    def test_failed_job_with_no_audit(self):
        bad = _result(passed=False, exitCode=2, verification=None, verificationEffective=None,
                      plan=None, failures=[{"type": "missing", "message": "缺少来源", "stack": "PRIVATE"}])
        bad["assessment"]["status"] = "attention_required"
        item = summarize_batch({"results": [bad]})["results"][0]
        self.assertFalse(item["passed"])
        self.assertEqual(item["exitCode"], 2)
        self.assertIsNone(item["verification"])
        self.assertIsNone(item["verificationEffective"])
        self.assertEqual(item["assessment"]["status"], "attention_required")
        self.assertEqual(item["failures"], [{"type": "missing", "message": "缺少来源"}])

    def test_partial_keeps_exceptions_and_raw_vs_effective(self):
        accepted = [{"location": "明细表!A1", "errorValue": "#NAME?"}]
        job = _result(verification={"passed": False, "checks": {"tieout": {"checked": False}}},
                      verificationEffective={"passed": True, "rawPassed": False,
                                             "acceptedExistingErrors": accepted,
                                             "unchangedPlaceholderCount": 6})
        job["assessment"].update(status="partial", exceptions=[{"id": "verify.excelErrors"}])
        item = summarize_batch({"results": [job]})["results"][0]
        self.assertFalse(item["verification"]["passed"])
        self.assertEqual(item["verification"]["unchecked"], ["tieout"])
        self.assertEqual(item["verificationEffective"], job["verificationEffective"])
        self.assertEqual(item["assessment"]["status"], "partial")
        self.assertEqual(item["assessment"]["exceptions"], job["assessment"]["exceptions"])

    def test_blocked_audit_keeps_error_location_without_cell_contents(self):
        error = {"type": "excel_error", "location": "明细表!B9", "errorValue": "#REF!"}
        report = {"passed": False, "failures": [dict(error, formula="PRIVATE-formula")]}
        job = _result(passed=False, exitCode=1, verification=report, verificationEffective=None)
        item = summarize_batch({"results": [job]})["results"][0]
        self.assertEqual(item["verification"]["failures"], [error])

    def test_dry_run_cells_and_unconfirmed_mappings(self):
        cells = {"kind": "cells", "dryRun": True, "verification": None,
                 "fill": {"attempted": False, "writtenCells": None, "sheetCounts": {"表": 1}}}
        job = _result(plan={"uncertainMappings": 2, "warnings": ["待确认归属：PRIVATE → 其他"]})
        first, second = summarize_batch({"results": [cells, job]})["results"]
        self.assertEqual(first, dict(cells, index=0))
        self.assertEqual(second["uncertainMappings"], 2)
        self.assertNotIn("PRIVATE", second["planWarnings"][0])

    def test_empty_batch_and_missing_results_keep_errors(self):
        for payload in ({"passed": False, "failures": [{"type": "bad_manifest"}]},
                        {"results": [], "failures": []}):
            self.assertEqual(summarize_batch(payload), payload)
