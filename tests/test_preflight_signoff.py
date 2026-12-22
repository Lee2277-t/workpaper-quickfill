"""Deterministic, non-COM tests for the read-only R11 signoff preflight."""

from __future__ import annotations

import argparse
import copy
import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from workpaper_quickfill import preflight_signoff as signoff
from workpaper_quickfill.errors import _FillError
from workpaper_quickfill.expense_verification import (
    _accepted_existing_errors,
    _evaluate_verification,
)


def _acceptance(status="blocked", full_delivery=None, **overrides):
    record = {
        "templateId": "0123456789ab",
        "code": "EA",
        "name": "EA 货币资金（新准则）.xlsx",
        "status": status,
        "sampleWritten": True,
        "sample": None,
        "fullDelivery": copy.deepcopy(full_delivery),
        "knownIssues": [],
        "blockedReason": None,
        "evidence": None,
    }
    record.update(overrides)
    return record


def _describe(
    *,
    curly=(),
    direct=(),
    upstream=(),
    latent=(),
    actual=(),
    blank_errors=None,
    status="blocked",
    full_delivery=None,
    acceptance=None,
    quote_repaired_copy=None,
    repaired_locations=None,
):
    """Build the real subjects.describe() shape with mocked evidence."""

    payload = {
        "command": "subjects",
        "passed": True,
        "templateId": "0123456789ab",
        "code": "EA",
        "name": "EA 货币资金（新准则）.xlsx",
        "tables": {},
        "toc": {},
        "formulaPreflight": {
            "ifCurlyQuoteLocations": list(curly),
            "brokenReferenceLocations": [],
            "brokenReferenceBreakdown": {
                "actualErrorLocations": list(actual),
                "latentLocations": list(latent),
            },
        },
        "externalFunctionPreflight": {
            "functionPrefix": "_xll.",
            "calls": [],
            "functionCellCounts": {},
            "errorClassification": {
                "directCall": copy.deepcopy(list(direct)),
                "possibleUpstream": copy.deepcopy(list(upstream)),
                "unknownCause": [],
            },
        },
        "blankRecalcErrors": copy.deepcopy(blank_errors),
        "acceptance": (
            acceptance if acceptance is not None else _acceptance(status, full_delivery)
        ),
    }
    if quote_repaired_copy is not None:
        payload["quoteRepairedCopy"] = quote_repaired_copy
    if repaired_locations is not None:
        payload["repairedQuoteLocations"] = list(repaired_locations)
    return payload


def _describe_legacy(
    *,
    curly=(),
    direct=(),
    upstream=(),
    latent=(),
    actual=(),
    blank_errors=None,
    status="blocked",
    full_delivery=None,
):
    """Alternate key names described in the R11 brief (list-shaped errors)."""

    errors = []
    if isinstance(blank_errors, dict):
        errors = [
            {"location": location, "errorValue": error}
            for location, error in blank_errors.items()
        ]
    elif blank_errors is not None:
        errors = copy.deepcopy(blank_errors)
    return {
        "templateId": "0123456789ab",
        "code": "EA",
        "name": "EA 货币资金（新准则）.xlsx",
        "formulaPreflight": {
            "curlyQuoteLocations": list(curly),
            "brokenReferenceBreakdown": {
                "actualErrorLocations": list(actual),
                "latentLocations": list(latent),
            },
        },
        "externalFunctions": {
            "errorClassification": {
                "directCall": copy.deepcopy(list(direct)),
                "possibleUpstream": copy.deepcopy(list(upstream)),
                "unknownCause": [],
            }
        },
        "blankRecalculation": {"errors": errors},
        "acceptance": _acceptance(status, full_delivery),
    }


class PreflightSignoffTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.template = self.root / "EA 货币资金（新准则）.xlsx"
        self.template.write_bytes(b"read-only-mock-workbook")

    def suggest(self, payload, template=None, expect_describe=True):
        path = template or self.template
        with patch.object(
            signoff.subjects, "describe", return_value=payload
        ) as mocked:
            result = signoff.suggest_signoff(path)
        if expect_describe:
            mocked.assert_called_once_with(str(path))
        return result

    # (1) 纯弯引号模板 -------------------------------------------------
    def test_pure_curly_quotes_are_recommended_and_compatible(self):
        payload = _describe(
            curly=["Sheet1!$E$30", "Sheet2!b2"],
            blank_errors={"Sheet1!E30": "#NAME?", "Sheet2!B2": "#NAME?"},
        )
        result = self.suggest(payload)

        self.assertEqual(result["command"], "preflight-signoff")
        self.assertTrue(result["passed"])
        self.assertEqual(result["exitCode"], 0)
        self.assertEqual(result["failures"], [])
        self.assertEqual(result["template"], str(self.template))
        self.assertEqual(result["templateId"], "0123456789ab")
        self.assertEqual(result["code"], "EA")
        self.assertEqual(result["name"], "EA 货币资金（新准则）.xlsx")
        self.assertEqual(result["status"], "blocked")
        self.assertEqual(result["blankErrorCount"], 2)
        self.assertEqual(result["manualReviewRequired"], [])

        self.assertEqual(len(result["recommendedSignoff"]), 2)
        self.assertEqual(
            [item["location"] for item in result["recommendedSignoff"]],
            ["Sheet1!E30", "Sheet2!B2"],
        )
        for item in result["recommendedSignoff"]:
            self.assertEqual(item["errorValue"], "#NAME?")
            self.assertEqual(item["category"], "curly_quote")
            self.assertEqual(item["reasons"], ["curly_quote"])

        expected = [
            {"location": "Sheet1!E30", "errorValue": "#NAME?"},
            {"location": "Sheet2!B2", "errorValue": "#NAME?"},
        ]
        self.assertEqual(result["acceptedExistingErrors"], expected)
        self.assertTrue(result["canClearWithSignoffOnly"])
        self.assertEqual(
            result["verifySnippet"],
            {"allowExistingPlaceholders": True, "acceptedExistingErrors": expected},
        )
        self.assertIn("只读证据", result["safetyNote"])
        self.assertIn("桌面 Excel", result["safetyNote"])
        self.assertIn("逐格一致", result["safetyNote"])
        self.assertIn("100% 拦截", result["safetyNote"])

        # The suggestion must be accepted verbatim by the profile loader ...
        loaded = _accepted_existing_errors(
            {"verify": {"acceptedExistingErrors": result["acceptedExistingErrors"]}}
        )
        self.assertEqual(loaded, expected)

        # ... and must excuse exactly these baseline errors in the policy gate.
        raw = {
            "passed": False,
            "failures": [
                {
                    "type": "excel_error",
                    "location": item["location"],
                    "errorValue": "#NAME?",
                }
                for item in expected
            ],
            "checks": {
                "excelErrors": {"checked": True, "passed": False, "errorCount": 2},
                "placeholders": {"checked": True, "passed": True},
            },
            "warnings": [],
        }
        effective = _evaluate_verification(
            raw, loaded, {item["location"]: "#NAME?" for item in expected}
        )
        self.assertTrue(effective["passed"])
        self.assertEqual(effective["remainingFailureCount"], 0)
        self.assertEqual(len(effective["acceptedExistingErrors"]), 2)
        self.assertEqual(effective["unusedAcceptedExistingErrors"], [])

    # (2) 外接函数 + 弯引号混合模板 ------------------------------------
    def test_mixed_external_functions_and_curly_quote_are_all_recommended(self):
        payload = _describe(
            curly=["Sheet1!A1"],
            direct=[
                {
                    "sheet": "Sheet1",
                    "cell": "B2",
                    "error": "#NAME?",
                    "functions": ["_xll.foo", "_xll.bar"],
                }
            ],
            upstream=[
                {
                    "sheet": "Sheet1",
                    "cell": "C3",
                    "error": "#NAME?",
                    "rootDirectCalls": [{"sheet": "Sheet1", "cell": "B2"}],
                }
            ],
            blank_errors={
                "Sheet1!C3": "#NAME?",
                "Sheet1!A1": "#NAME?",
                "Sheet1!B2": "#NAME?",
            },
        )
        result = self.suggest(payload)

        self.assertTrue(result["canClearWithSignoffOnly"])
        self.assertEqual(result["manualReviewRequired"], [])
        self.assertEqual(result["blankErrorCount"], 3)
        self.assertEqual(
            [item["location"] for item in result["recommendedSignoff"]],
            ["Sheet1!A1", "Sheet1!B2", "Sheet1!C3"],
        )
        items = {item["location"]: item for item in result["recommendedSignoff"]}

        curly = items["Sheet1!A1"]
        self.assertEqual(curly["category"], "curly_quote")
        self.assertEqual(curly["reasons"], ["curly_quote"])
        self.assertNotIn("externalFunctions", curly)
        self.assertNotIn("rootDirectCalls", curly)

        direct = items["Sheet1!B2"]
        self.assertEqual(direct["category"], "external_function_direct")
        self.assertEqual(direct["reasons"], ["external_function_direct"])
        self.assertEqual(direct["externalFunctions"], ["_xll.foo", "_xll.bar"])
        self.assertNotIn("rootDirectCalls", direct)

        upstream = items["Sheet1!C3"]
        self.assertEqual(upstream["category"], "external_function_upstream")
        self.assertEqual(upstream["reasons"], ["external_function_upstream"])
        self.assertEqual(
            upstream["rootDirectCalls"], [{"sheet": "Sheet1", "cell": "B2"}]
        )
        self.assertNotIn("externalFunctions", upstream)

        self.assertEqual(
            result["acceptedExistingErrors"],
            [
                {"location": "Sheet1!A1", "errorValue": "#NAME?"},
                {"location": "Sheet1!B2", "errorValue": "#NAME?"},
                {"location": "Sheet1!C3", "errorValue": "#NAME?"},
            ],
        )

    def test_curly_plus_external_keeps_both_reasons(self):
        payload = _describe(
            curly=["Sheet1!A1"],
            direct=[
                {
                    "sheet": "Sheet1",
                    "cell": "A1",
                    "error": "#NAME?",
                    "functions": ["_xll.foo"],
                }
            ],
            blank_errors={"Sheet1!A1": "#NAME?"},
        )
        result = self.suggest(payload)
        item = result["recommendedSignoff"][0]
        self.assertEqual(item["category"], "curly_quote")
        self.assertEqual(
            item["reasons"], ["curly_quote", "external_function_direct"]
        )
        self.assertEqual(item["externalFunctions"], ["_xll.foo"])
        self.assertTrue(result["canClearWithSignoffOnly"])

    def test_external_root_cause_with_conflicting_error_is_not_proof(self):
        payload = _describe(
            direct=[
                {
                    "sheet": "Sheet1",
                    "cell": "A1",
                    "error": "#REF!",
                    "functions": ["_xll.foo"],
                }
            ],
            blank_errors={"Sheet1!A1": "#NAME?"},
        )
        result = self.suggest(payload)
        self.assertEqual(result["acceptedExistingErrors"], [])
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(len(result["manualReviewRequired"]), 1)
        self.assertEqual(
            result["manualReviewRequired"][0]["reason"], "unknown_name_error"
        )
        self.assertFalse(result["canClearWithSignoffOnly"])

    # (3) 复合模板：#REF! / #DIV/0! / 未知根因 #NAME? -------------------
    def test_only_proven_name_errors_are_recommended(self):
        errors = {
            "Sheet1!A1": "#NAME?",   # 弯引号根因 -> 推荐
            "Sheet1!B2": "#REF!",    # 实际断链 -> 人工
            "Sheet1!C3": "#DIV/0!",  # 弯引号位置但错值非 #NAME? -> 人工
            "Sheet1!D4": "#NAME?",   # 无根因证明 -> 人工
            "Sheet1!E5": "#VALUE!",
            "Sheet1!F6": "#NUM!",
            "Sheet1!G7": "#N/A",
            "Sheet1!H8": "#SPILL!",
            "Sheet1!I9": "#CALC!",
        }
        payload = _describe(
            curly=["Sheet1!A1", "Sheet1!C3"],
            actual=["Sheet1!B2", "Sheet1!E5"],
            blank_errors=errors,
        )
        result = self.suggest(payload)

        self.assertFalse(result["canClearWithSignoffOnly"])
        self.assertEqual(result["blankErrorCount"], len(errors))
        self.assertEqual(
            result["acceptedExistingErrors"],
            [{"location": "Sheet1!A1", "errorValue": "#NAME?"}],
        )
        self.assertEqual(
            [item["location"] for item in result["recommendedSignoff"]],
            ["Sheet1!A1"],
        )

        manual = {item["location"]: item for item in result["manualReviewRequired"]}
        self.assertEqual(set(manual), set(errors) - {"Sheet1!A1"})
        self.assertEqual(manual["Sheet1!B2"]["reason"], "broken_ref_actual")
        self.assertEqual(manual["Sheet1!B2"]["errorValue"], "#REF!")
        self.assertEqual(manual["Sheet1!C3"]["reason"], "formula_runtime_error")
        self.assertEqual(manual["Sheet1!D4"]["reason"], "unknown_name_error")
        self.assertEqual(manual["Sheet1!E5"]["reason"], "broken_ref_actual")
        for location in ("Sheet1!F6", "Sheet1!G7", "Sheet1!H8", "Sheet1!I9"):
            self.assertEqual(manual[location]["reason"], "formula_runtime_error")
        for entry in result["manualReviewRequired"]:
            self.assertTrue(entry["reasonText"])

        forbidden = {"#REF!", "#DIV/0!", "#VALUE!", "#NUM!", "#N/A", "#SPILL!", "#CALC!"}
        for item in result["acceptedExistingErrors"]:
            self.assertNotIn(item["errorValue"], forbidden)
            self.assertEqual(item["errorValue"], "#NAME?")
        accepted_locations = {
            item["location"] for item in result["acceptedExistingErrors"]
        }
        self.assertTrue(accepted_locations.isdisjoint(set(manual)))
        self.assertEqual(
            result["verifySnippet"]["acceptedExistingErrors"],
            result["acceptedExistingErrors"],
        )
        self.assertNotIn("Sheet1!D4", accepted_locations)

    def test_actual_broken_reference_overrides_curly_name_error(self):
        payload = _describe(
            curly=["Sheet1!A1"],
            actual=["Sheet1!A1"],
            blank_errors={"Sheet1!A1": "#NAME?"},
        )
        result = self.suggest(payload)
        self.assertEqual(result["acceptedExistingErrors"], [])
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(len(result["manualReviewRequired"]), 1)
        entry = result["manualReviewRequired"][0]
        self.assertEqual(entry["location"], "Sheet1!A1")
        self.assertEqual(entry["errorValue"], "#NAME?")
        self.assertEqual(entry["reason"], "broken_ref_actual")
        self.assertFalse(result["canClearWithSignoffOnly"])

    def test_latent_broken_reference_removes_signoff_for_same_location(self):
        payload = _describe(
            curly=["Sheet1!A1"],
            latent=["Sheet1!A1"],
            blank_errors={"Sheet1!A1": "#NAME?"},
        )
        result = self.suggest(payload)
        self.assertEqual(result["acceptedExistingErrors"], [])
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(len(result["manualReviewRequired"]), 1)
        self.assertEqual(
            result["manualReviewRequired"][0]["reason"], "broken_ref_latent"
        )
        self.assertFalse(result["canClearWithSignoffOnly"])

    # (4) 类似 JE / HN：空白 0 错但被硬拦截 -----------------------------
    def test_je_like_latent_broken_ref_and_failed_delivery_block_signoff(self):
        delivery = {
            "attempted": True,
            "passed": False,
            "evidence": "docs/delivery-batch.json",
            "verifiedCells": 0,
            "unchangedPlaceholders": 1,
            "note": "Excel 错误",
        }
        payload = _describe(
            latent=["Sheet1!A1"],
            blank_errors={},
            acceptance=_acceptance(
                "blocked",
                delivery,
                blockedReason="完整交付被拦截（Excel 错误）。",
                knownIssues=["完整交付被拦截：Excel 错误。"],
            ),
        )
        result = self.suggest(payload)

        self.assertEqual(result["blankErrorCount"], 0)
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(result["acceptedExistingErrors"], [])
        self.assertFalse(result["canClearWithSignoffOnly"])

        manual = {item["reason"]: item for item in result["manualReviewRequired"]}
        self.assertIn("broken_ref_latent", manual)
        self.assertIn("full_delivery_blocked", manual)
        self.assertEqual(manual["broken_ref_latent"]["location"], "Sheet1!A1")
        self.assertEqual(manual["broken_ref_latent"]["errorValue"], "#REF!")
        blocked = manual["full_delivery_blocked"]
        self.assertEqual(blocked["location"], "fullDelivery")
        self.assertEqual(blocked["fullDelivery"]["note"], "Excel 错误")
        self.assertEqual(blocked["blockedReason"], "完整交付被拦截（Excel 错误）。")
        self.assertEqual(blocked["knownIssues"], ["完整交付被拦截：Excel 错误。"])

    def test_hn_like_sum_range_delivery_block_alone_blocks_signoff(self):
        delivery = {
            "attempted": True,
            "passed": False,
            "verifiedCells": 0,
            "unchangedPlaceholders": 0,
            "note": "求和范围",
        }
        payload = _describe(blank_errors={}, full_delivery=delivery)
        result = self.suggest(payload)

        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(result["acceptedExistingErrors"], [])
        self.assertFalse(result["canClearWithSignoffOnly"])
        self.assertEqual(len(result["manualReviewRequired"]), 1)
        entry = result["manualReviewRequired"][0]
        self.assertEqual(entry["reason"], "full_delivery_blocked")
        self.assertEqual(entry["fullDelivery"]["note"], "求和范围")

    def test_zero_blank_errors_without_hard_block_cannot_clear(self):
        payload = _describe(blank_errors={})
        result = self.suggest(payload)
        self.assertTrue(result["passed"])
        self.assertEqual(result["blankErrorCount"], 0)
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(result["manualReviewRequired"], [])
        self.assertFalse(result["canClearWithSignoffOnly"])

    # (5) 已 full-passed 模板 -------------------------------------------
    def test_full_passed_template_never_clears_with_signoff_only(self):
        delivery = {
            "attempted": True,
            "passed": True,
            "evidence": "docs/delivery-batch.json",
            "verifiedCells": 3,
            "unchangedPlaceholders": 0,
        }
        payload = _describe(
            blank_errors={}, status="full-passed", full_delivery=delivery
        )
        result = self.suggest(payload)
        self.assertEqual(result["status"], "full-passed")
        self.assertEqual(result["acceptedExistingErrors"], [])
        self.assertEqual(result["manualReviewRequired"], [])
        self.assertFalse(result["canClearWithSignoffOnly"])

    def test_full_passed_status_blocks_signoff_even_with_proven_errors(self):
        payload = _describe(
            curly=["Sheet1!A1"],
            blank_errors={"Sheet1!A1": "#NAME?"},
            status="full-passed",
            full_delivery={"attempted": True, "passed": True},
        )
        result = self.suggest(payload)
        self.assertEqual(len(result["recommendedSignoff"]), 1)
        self.assertFalse(result["canClearWithSignoffOnly"])

    # (6) 缺失 / 非法模板文件 -------------------------------------------
    def test_missing_or_invalid_template_returns_canonical_failure(self):
        missing = self.root / "missing.xlsx"
        with patch.object(signoff.subjects, "describe") as mocked:
            result = signoff.suggest_signoff(missing)
        mocked.assert_not_called()
        self.assertEqual(result["command"], "preflight-signoff")
        self.assertFalse(result["passed"])
        self.assertEqual(result["exitCode"], 2)
        self.assertEqual(result["failures"][0]["type"], "template_not_found")
        self.assertTrue(result["failures"][0]["message"])
        self.assertFalse(result["canClearWithSignoffOnly"])
        self.assertEqual(result["acceptedExistingErrors"], [])
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(result["manualReviewRequired"], [])

        other = self.root / "template.txt"
        other.write_text("x", encoding="utf-8")
        with patch.object(signoff.subjects, "describe") as mocked:
            result = signoff.suggest_signoff(other)
        mocked.assert_not_called()
        self.assertFalse(result["passed"])
        self.assertEqual(result["exitCode"], 2)
        self.assertEqual(result["failures"][0]["type"], "unsupported_template")

        with patch.object(signoff.subjects, "describe") as mocked:
            result = signoff.suggest_signoff(self.root)
        mocked.assert_not_called()
        self.assertFalse(result["passed"])
        self.assertEqual(result["exitCode"], 2)
        self.assertEqual(result["failures"][0]["type"], "template_invalid")

    def test_describe_fill_error_becomes_canonical_failure(self):
        with patch.object(
            signoff.subjects,
            "describe",
            side_effect=_FillError("subject_invalid", "模板与登记的 2024 原版不一致。"),
        ):
            result = signoff.suggest_signoff(self.template)
        self.assertEqual(result["command"], "preflight-signoff")
        self.assertFalse(result["passed"])
        self.assertEqual(result["exitCode"], 2)
        self.assertEqual(
            result["failures"],
            [{"type": "subject_invalid", "message": "模板与登记的 2024 原版不一致。"}],
        )
        self.assertEqual(result["acceptedExistingErrors"], [])

    # 其他：兼容旧键名、空证据、去重排序、只读、参数适配 ----------------
    def test_legacy_describe_keys_are_supported(self):
        payload = _describe_legacy(
            curly=["Sheet1!$a$1"],
            direct=[
                {
                    "sheet": "Sheet1",
                    "cell": "B2",
                    "error": "#NAME?",
                    "functions": ["_xll.foo"],
                }
            ],
            upstream=[
                {
                    "sheet": "Sheet1",
                    "cell": "C3",
                    "error": "#NAME?",
                    "rootDirectCalls": [{"sheet": "Sheet1", "cell": "B2"}],
                }
            ],
            blank_errors={
                "Sheet1!A1": "#NAME?",
                "Sheet1!B2": "#NAME?",
                "Sheet1!C3": "#NAME?",
            },
        )
        result = self.suggest(payload)
        self.assertTrue(result["passed"])
        self.assertEqual(result["blankErrorCount"], 3)
        self.assertEqual(
            [item["location"] for item in result["acceptedExistingErrors"]],
            ["Sheet1!A1", "Sheet1!B2", "Sheet1!C3"],
        )
        self.assertEqual(
            [item["category"] for item in result["recommendedSignoff"]],
            [
                "curly_quote",
                "external_function_direct",
                "external_function_upstream",
            ],
        )
        self.assertTrue(result["canClearWithSignoffOnly"])

    def test_missing_blank_recalculation_evidence_is_treated_as_empty(self):
        payload = _describe(blank_errors=None)
        result = self.suggest(payload)
        self.assertTrue(result["passed"])
        self.assertEqual(result["blankErrorCount"], 0)
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(result["acceptedExistingErrors"], [])
        self.assertFalse(result["canClearWithSignoffOnly"])
        self.assertFalse(result["quoteRepairedCopy"])
        self.assertEqual(result["resolvedByQuoteRepair"], [])

    # (7) repair-quotes 受控修复副本协同闭环 -------------------------------
    def test_repaired_copy_p5_resolves_curly_and_keeps_external_signoff(self):
        payload = _describe(
            quote_repaired_copy=True,
            repaired_locations=["Sheet1!C5"],
            direct=[
                {
                    "sheet": "Sheet1",
                    "cell": "D7",
                    "error": "#NAME?",
                    "functions": ["_xll.foo"],
                }
            ],
            blank_errors={"Sheet1!C5": "#NAME?", "Sheet1!D7": "#NAME?"},
        )
        result = self.suggest(payload)

        self.assertTrue(result["quoteRepairedCopy"])
        self.assertEqual(
            result["resolvedByQuoteRepair"],
            [
                {
                    "location": "Sheet1!C5",
                    "errorValue": "#NAME?",
                    "category": "curly_quote_repaired",
                    "reasonText": result["resolvedByQuoteRepair"][0]["reasonText"],
                }
            ],
        )
        self.assertTrue(result["resolvedByQuoteRepair"][0]["reasonText"])
        self.assertEqual(
            [item["location"] for item in result["recommendedSignoff"]],
            ["Sheet1!D7"],
        )
        self.assertEqual(
            result["recommendedSignoff"][0]["category"], "external_function_direct"
        )
        self.assertEqual(result["manualReviewRequired"], [])
        self.assertEqual(
            result["acceptedExistingErrors"],
            [{"location": "Sheet1!D7", "errorValue": "#NAME?"}],
        )
        self.assertEqual(
            result["verifySnippet"]["acceptedExistingErrors"],
            result["acceptedExistingErrors"],
        )
        self.assertTrue(result["canClearWithSignoffOnly"])

    def test_repaired_copy_p2_curly_only_resolves_everything(self):
        payload = _describe(
            quote_repaired_copy=True,
            repaired_locations=["Sheet2!$d$4", "Sheet1!$b$2"],
            blank_errors={"Sheet2!D4": "#NAME?", "Sheet1!B2": "#NAME?"},
        )
        result = self.suggest(payload)

        self.assertTrue(result["quoteRepairedCopy"])
        self.assertEqual(
            [item["location"] for item in result["resolvedByQuoteRepair"]],
            ["Sheet1!B2", "Sheet2!D4"],
        )
        for item in result["resolvedByQuoteRepair"]:
            self.assertEqual(item["errorValue"], "#NAME?")
            self.assertEqual(item["category"], "curly_quote_repaired")
            self.assertTrue(item["reasonText"])
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(result["manualReviewRequired"], [])
        self.assertEqual(result["acceptedExistingErrors"], [])
        self.assertEqual(
            result["verifySnippet"]["acceptedExistingErrors"], []
        )
        self.assertFalse(result["canClearWithSignoffOnly"])

    def test_repaired_copy_same_cell_with_external_function_stays_signoff(self):
        payload = _describe(
            quote_repaired_copy=True,
            repaired_locations=["Sheet1!A1"],
            direct=[
                {
                    "sheet": "Sheet1",
                    "cell": "A1",
                    "error": "#NAME?",
                    "functions": ["_xll.foo"],
                }
            ],
            blank_errors={"Sheet1!A1": "#NAME?"},
        )
        result = self.suggest(payload)

        self.assertEqual(result["resolvedByQuoteRepair"], [])
        self.assertEqual(result["manualReviewRequired"], [])
        self.assertEqual(
            [item["location"] for item in result["recommendedSignoff"]],
            ["Sheet1!A1"],
        )
        self.assertEqual(
            result["recommendedSignoff"][0]["category"], "external_function_direct"
        )
        self.assertTrue(result["canClearWithSignoffOnly"])

    def test_repaired_copy_ref_error_at_same_cell_stays_manual(self):
        blank_ref = _describe(
            quote_repaired_copy=True,
            repaired_locations=["Sheet1!A1"],
            blank_errors={"Sheet1!A1": "#REF!"},
        )
        result = self.suggest(blank_ref)
        self.assertEqual(result["resolvedByQuoteRepair"], [])
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(len(result["manualReviewRequired"]), 1)
        self.assertEqual(
            result["manualReviewRequired"][0]["reason"], "broken_ref_actual"
        )
        self.assertEqual(result["manualReviewRequired"][0]["errorValue"], "#REF!")
        self.assertFalse(result["canClearWithSignoffOnly"])

        actual_ref = _describe(
            quote_repaired_copy=True,
            repaired_locations=["Sheet1!A1"],
            actual=["Sheet1!A1"],
            blank_errors={"Sheet1!A1": "#NAME?"},
        )
        result = self.suggest(actual_ref)
        self.assertEqual(result["resolvedByQuoteRepair"], [])
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(len(result["manualReviewRequired"]), 1)
        self.assertEqual(
            result["manualReviewRequired"][0]["reason"], "broken_ref_actual"
        )
        self.assertFalse(result["canClearWithSignoffOnly"])

    def test_repaired_copy_live_curly_hit_is_never_resolved(self):
        payload = _describe(
            quote_repaired_copy=True,
            repaired_locations=["Sheet1!A1"],
            curly=["Sheet1!$a$1"],
            blank_errors={"Sheet1!A1": "#NAME?"},
        )
        result = self.suggest(payload)

        self.assertEqual(result["resolvedByQuoteRepair"], [])
        self.assertEqual(result["manualReviewRequired"], [])
        self.assertEqual(
            [item["location"] for item in result["recommendedSignoff"]],
            ["Sheet1!A1"],
        )
        self.assertEqual(
            result["recommendedSignoff"][0]["category"], "curly_quote"
        )
        self.assertTrue(result["canClearWithSignoffOnly"])

    def test_repaired_locations_are_ignored_without_repaired_copy_flag(self):
        for flag in (None, False):
            with self.subTest(flag=flag):
                payload = _describe(
                    quote_repaired_copy=flag,
                    repaired_locations=["Sheet1!A1"],
                    blank_errors={"Sheet1!A1": "#NAME?"},
                )
                result = self.suggest(payload)
                self.assertFalse(result["quoteRepairedCopy"])
                self.assertEqual(result["resolvedByQuoteRepair"], [])
                self.assertEqual(result["recommendedSignoff"], [])
                self.assertEqual(len(result["manualReviewRequired"]), 1)
                self.assertEqual(
                    result["manualReviewRequired"][0]["reason"],
                    "unknown_name_error",
                )
                self.assertFalse(result["canClearWithSignoffOnly"])

    def test_original_template_fields_default_to_empty_and_behavior_unchanged(self):
        payload = _describe(
            curly=["Sheet1!A1"], blank_errors={"Sheet1!A1": "#NAME?"}
        )
        self.assertNotIn("quoteRepairedCopy", payload)
        self.assertNotIn("repairedQuoteLocations", payload)
        result = self.suggest(payload)
        self.assertFalse(result["quoteRepairedCopy"])
        self.assertEqual(result["resolvedByQuoteRepair"], [])
        self.assertEqual(
            result["acceptedExistingErrors"],
            [{"location": "Sheet1!A1", "errorValue": "#NAME?"}],
        )
        self.assertTrue(result["canClearWithSignoffOnly"])

        failure = signoff.suggest_signoff(self.root / "missing.xlsx")
        self.assertFalse(failure["passed"])
        self.assertIs(failure["quoteRepairedCopy"], False)
        self.assertEqual(failure["resolvedByQuoteRepair"], [])

    def test_repaired_copy_latent_ref_at_same_cell_stays_manual_and_not_resolved(self):
        payload = _describe(
            curly=[],
            latent=["Sheet1!E30"],
            blank_errors={"Sheet1!E30": "#NAME?"},
        )
        payload["quoteRepairedCopy"] = True
        payload["repairedQuoteLocations"] = ["Sheet1!E30"]
        result = self.suggest(payload)
        self.assertTrue(result["quoteRepairedCopy"])
        self.assertEqual(result["resolvedByQuoteRepair"], [])
        self.assertEqual(result["recommendedSignoff"], [])
        self.assertEqual(result["acceptedExistingErrors"], [])
        self.assertEqual(
            [item["location"] for item in result["manualReviewRequired"]],
            ["Sheet1!E30"],
        )
        self.assertFalse(result["canClearWithSignoffOnly"])

    def test_locations_are_normalized_and_deterministically_sorted(self):
        payload = _describe(
            curly=["Sheet2!$d$4", "Sheet1!E10", "Sheet1!$E$2", "Sheet1!b3"],
            blank_errors={
                "Sheet1!B3": "#NAME?",
                "Sheet2!D4": "#NAME?",
                "Sheet1!E10": "#NAME?",
                "Sheet1!E2": "#NAME?",
            },
        )
        result = self.suggest(payload)
        self.assertEqual(
            [item["location"] for item in result["acceptedExistingErrors"]],
            ["Sheet1!E2", "Sheet1!B3", "Sheet1!E10", "Sheet2!D4"],
        )
        self.assertEqual(
            result["acceptedExistingErrors"],
            [
                {"location": "Sheet1!E2", "errorValue": "#NAME?"},
                {"location": "Sheet1!B3", "errorValue": "#NAME?"},
                {"location": "Sheet1!E10", "errorValue": "#NAME?"},
                {"location": "Sheet2!D4", "errorValue": "#NAME?"},
            ],
        )

    def test_suggestion_never_writes_to_the_template_or_directory(self):
        before_bytes = self.template.read_bytes()
        before_entries = sorted(path.name for path in self.root.iterdir())
        payload = _describe(
            curly=["Sheet1!A1"], blank_errors={"Sheet1!A1": "#NAME?"}
        )
        with patch.object(signoff.subjects, "describe", return_value=payload):
            result = signoff.suggest_signoff(self.template)
        self.assertTrue(result["passed"])
        self.assertEqual(self.template.read_bytes(), before_bytes)
        self.assertEqual(
            sorted(path.name for path in self.root.iterdir()), before_entries
        )

    def test_suggest_signoff_from_args_reads_template_attribute(self):
        payload = _describe(
            curly=["Sheet1!A1"], blank_errors={"Sheet1!A1": "#NAME?"}
        )
        args = argparse.Namespace(template=str(self.template))
        with patch.object(signoff.subjects, "describe", return_value=payload):
            result = signoff.suggest_signoff_from_args(args)
        self.assertTrue(result["passed"])
        self.assertEqual(
            result["acceptedExistingErrors"],
            [{"location": "Sheet1!A1", "errorValue": "#NAME?"}],
        )

        with patch.object(signoff.subjects, "describe") as mocked:
            missing = signoff.suggest_signoff_from_args(argparse.Namespace())
        mocked.assert_not_called()
        self.assertFalse(missing["passed"])
        self.assertEqual(missing["exitCode"], 2)
        self.assertEqual(missing["failures"][0]["type"], "template_missing")

        with patch.object(signoff.subjects, "describe", return_value=payload):
            mapped = signoff.suggest_signoff_from_args(
                {"template": str(self.template)}
            )
        self.assertTrue(mapped["passed"])

    def test_cli_preflight_signoff_subcommand_dispatches_compact(self):
        from workpaper_quickfill import cli

        payload = _describe(
            curly=["Sheet1!A1"], blank_errors={"Sheet1!A1": "#NAME?"}
        )
        args = cli.build_parser().parse_args(
            ["preflight-signoff", "--template", str(self.template), "--compact"]
        )
        self.assertEqual(args.subcommand, "preflight-signoff")
        self.assertTrue(args.compact)
        stdout = io.StringIO()
        with patch.object(
            signoff.subjects, "describe", return_value=payload
        ), redirect_stdout(stdout):
            code = cli.main(
                [
                    "preflight-signoff",
                    "--template",
                    str(self.template),
                    "--compact",
                ]
            )
        self.assertEqual(code, 0)
        text = stdout.getvalue()
        self.assertEqual(text.count("\n"), 1)
        parsed = json.loads(text)
        self.assertEqual(parsed["command"], "preflight-signoff")
        self.assertTrue(parsed["passed"])
        self.assertEqual(
            parsed["acceptedExistingErrors"],
            [{"location": "Sheet1!A1", "errorValue": "#NAME?"}],
        )

    # (8) 批量模式：混合统计、隔离失败与结果顺序 --------------------------
    def test_suggest_signoff_batch_mixed_scenario_isolates_failure_and_counts(self):
        full = self.root / "full.xlsx"
        p5 = self.root / "p5.xlsx"
        p2 = self.root / "p2-repaired.xlsx"
        ref = self.root / "ref.xlsx"
        for path in (full, p5, p2, ref):
            path.write_bytes(b"read-only-mock-workbook")
        missing = self.root / "missing.xlsx"

        payloads = {
            str(full): _describe(
                blank_errors={},
                status="full-passed",
                full_delivery={"attempted": True, "passed": True},
            ),
            str(p5): _describe(
                curly=["Sheet1!A1"], blank_errors={"Sheet1!A1": "#NAME?"}
            ),
            str(p2): _describe(
                quote_repaired_copy=True,
                repaired_locations=["Sheet1!B2"],
                blank_errors={"Sheet1!B2": "#NAME?"},
            ),
            str(ref): _describe(
                actual=["Sheet1!C3"], blank_errors={"Sheet1!C3": "#REF!"}
            ),
        }
        order = [full, missing, p5, p2, ref]
        with patch.object(
            signoff.subjects, "describe", side_effect=lambda value: payloads[value]
        ) as mocked:
            result = signoff.suggest_signoff_batch(order)

        self.assertEqual(
            [call.args[0] for call in mocked.call_args_list],
            [str(full), str(p5), str(p2), str(ref)],
        )
        self.assertEqual(result["command"], "preflight-signoff-batch")
        self.assertFalse(result["passed"])
        self.assertEqual(result["exitCode"], 2)
        self.assertEqual(result["total"], 5)
        self.assertEqual(result["passedCount"], 4)
        self.assertEqual(result["failedCount"], 1)
        self.assertEqual(result["canClearWithSignoffOnlyCount"], 1)
        self.assertEqual(result["repairedAlreadyClearCount"], 1)
        self.assertEqual(result["fullPassedCount"], 1)
        self.assertEqual(result["manualReviewCount"], 1)
        self.assertEqual(result["failures"], [])
        self.assertIsInstance(result["elapsedMs"], int)
        self.assertEqual(
            [item["template"] for item in result["results"]],
            [str(path) for path in order],
        )
        self.assertEqual(
            [item["passed"] for item in result["results"]],
            [True, False, True, True, True],
        )
        self.assertEqual(
            result["results"][1]["failures"][0]["type"], "template_not_found"
        )
        self.assertEqual(result["results"][0]["status"], "full-passed")
        for item in result["results"][:4]:
            self.assertIn("verifySnippet", item)
            self.assertEqual(
                item["verifySnippet"]["acceptedExistingErrors"],
                item["acceptedExistingErrors"],
            )

    def test_suggest_signoff_batch_empty_or_non_sequence_returns_canonical_failure(self):
        for value in (None, [], (), "", b"x", 123, {"templates": []}):
            with self.subTest(value=repr(value)):
                result = signoff.suggest_signoff_batch(value)
                self.assertEqual(result["command"], "preflight-signoff-batch")
                self.assertFalse(result["passed"])
                self.assertEqual(result["exitCode"], 2)
                self.assertEqual(result["total"], 0)
                self.assertEqual(result["passedCount"], 0)
                self.assertEqual(result["failedCount"], 0)
                self.assertEqual(result["canClearWithSignoffOnlyCount"], 0)
                self.assertEqual(result["repairedAlreadyClearCount"], 0)
                self.assertEqual(result["fullPassedCount"], 0)
                self.assertEqual(result["manualReviewCount"], 0)
                self.assertEqual(result["results"], [])
                self.assertEqual(
                    result["failures"][0]["type"],
                    "preflight_signoff_batch_empty",
                )
                self.assertTrue(result["failures"][0]["message"])
                self.assertIsInstance(result["elapsedMs"], int)

    def test_suggest_signoff_from_args_single_template_forms_stay_legacy(self):
        payload = _describe(
            curly=["Sheet1!A1"], blank_errors={"Sheet1!A1": "#NAME?"}
        )
        for raw in (str(self.template), [str(self.template)]):
            with self.subTest(raw=raw):
                with patch.object(
                    signoff.subjects, "describe", return_value=payload
                ) as mocked:
                    result = signoff.suggest_signoff_from_args(
                        argparse.Namespace(template=raw)
                    )
                mocked.assert_called_once_with(str(self.template))
                self.assertEqual(result["command"], "preflight-signoff")
                self.assertTrue(result["passed"])
                self.assertEqual(result["exitCode"], 0)

    def test_suggest_signoff_from_args_multi_template_returns_batch(self):
        second = self.root / "second.xlsx"
        second.write_bytes(b"read-only-mock-workbook")
        payload = _describe(
            curly=["Sheet1!A1"], blank_errors={"Sheet1!A1": "#NAME?"}
        )
        with patch.object(
            signoff.subjects, "describe", return_value=payload
        ) as mocked:
            result = signoff.suggest_signoff_from_args(
                argparse.Namespace(
                    template=[str(self.template), str(second)]
                )
            )
        self.assertEqual(result["command"], "preflight-signoff-batch")
        self.assertTrue(result["passed"])
        self.assertEqual(result["exitCode"], 0)
        self.assertEqual(result["total"], 2)
        self.assertEqual(result["passedCount"], 2)
        self.assertEqual(
            [call.args[0] for call in mocked.call_args_list],
            [str(self.template), str(second)],
        )
        self.assertEqual(
            [item["template"] for item in result["results"]],
            [str(self.template), str(second)],
        )

    def test_suggest_signoff_from_args_manifest_formats_resolve_relative_paths(self):
        template_dir = self.root / "tpls"
        template_dir.mkdir()
        first = template_dir / "a.xlsx"
        second = template_dir / "b.xlsx"
        first.write_bytes(b"read-only-mock-workbook")
        second.write_bytes(b"read-only-mock-workbook")
        manifest_dir = self.root / "manifests"
        manifest_dir.mkdir()
        payload = _describe(
            curly=["Sheet1!A1"], blank_errors={"Sheet1!A1": "#NAME?"}
        )
        cases = (
            (
                "templates",
                {"templates": ["../tpls/a.xlsx", "../tpls/b.xlsx"]},
            ),
            (
                "jobs",
                {
                    "jobs": [
                        {"template": "../tpls/a.xlsx"},
                        {"template": "../tpls/b.xlsx"},
                    ]
                },
            ),
            (
                "array",
                ["../tpls/a.xlsx", {"template": "../tpls/b.xlsx"}],
            ),
        )
        expected = [str(first.resolve()), str(second.resolve())]
        for name, content in cases:
            with self.subTest(format=name):
                manifest = manifest_dir / f"{name}.json"
                manifest.write_text(
                    json.dumps(content, ensure_ascii=False), encoding="utf-8"
                )
                with patch.object(
                    signoff.subjects, "describe", return_value=payload
                ) as mocked:
                    result = signoff.suggest_signoff_from_args(
                        argparse.Namespace(manifest=str(manifest))
                    )
                self.assertEqual(result["command"], "preflight-signoff-batch")
                self.assertTrue(result["passed"])
                self.assertEqual(result["exitCode"], 0)
                self.assertEqual(result["total"], 2)
                self.assertEqual(result["passedCount"], 2)
                self.assertEqual(result["failedCount"], 0)
                self.assertEqual(
                    [item["template"] for item in result["results"]],
                    expected,
                )
                self.assertEqual(
                    [call.args[0] for call in mocked.call_args_list],
                    expected,
                )

    def test_suggest_signoff_from_args_merges_template_before_manifest(self):
        second = self.root / "second.xlsx"
        second.write_bytes(b"read-only-mock-workbook")
        manifest = self.root / "jobs.json"
        manifest.write_text(
            json.dumps({"templates": [second.name]}, ensure_ascii=False),
            encoding="utf-8",
        )
        payload = _describe(
            curly=["Sheet1!A1"], blank_errors={"Sheet1!A1": "#NAME?"}
        )
        expected = [str(self.template), str(second.resolve())]
        with patch.object(
            signoff.subjects, "describe", return_value=payload
        ) as mocked:
            result = signoff.suggest_signoff_from_args(
                argparse.Namespace(
                    template=[str(self.template)], manifest=str(manifest)
                )
            )
        self.assertEqual(result["command"], "preflight-signoff-batch")
        self.assertEqual(result["total"], 2)
        self.assertEqual(
            [call.args[0] for call in mocked.call_args_list], expected
        )
        self.assertEqual(
            [item["template"] for item in result["results"]], expected
        )

    def test_suggest_signoff_from_args_manifest_failures_return_exit_2(self):
        def check(manifest, expected_type):
            with patch.object(signoff.subjects, "describe") as mocked:
                result = signoff.suggest_signoff_from_args(
                    argparse.Namespace(manifest=str(manifest))
                )
            mocked.assert_not_called()
            self.assertEqual(result["command"], "preflight-signoff-batch")
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertEqual(result["total"], 0)
            self.assertEqual(result["results"], [])
            self.assertEqual(result["failures"][0]["type"], expected_type)
            self.assertTrue(result["failures"][0]["message"])
            return result

        check(
            self.root / "missing-manifest.json",
            "preflight_signoff_manifest_missing",
        )
        malformed = self.root / "malformed.json"
        malformed.write_text("{not-json", encoding="utf-8")
        check(malformed, "preflight_signoff_manifest_invalid")

        bad_shape = self.root / "bad-shape.json"
        bad_shape.write_text(
            json.dumps({"jobs": "not-a-list"}, ensure_ascii=False),
            encoding="utf-8",
        )
        check(bad_shape, "preflight_signoff_manifest_invalid")
        no_key = self.root / "no-key.json"
        no_key.write_text(json.dumps({}), encoding="utf-8")
        check(no_key, "preflight_signoff_manifest_invalid")
        bad_entry = self.root / "bad-entry.json"
        bad_entry.write_text(
            json.dumps({"templates": [{"template": ""}]}),
            encoding="utf-8",
        )
        check(bad_entry, "preflight_signoff_manifest_invalid")
        scalar = self.root / "scalar.json"
        scalar.write_text("1", encoding="utf-8")
        check(scalar, "preflight_signoff_manifest_invalid")

        empty = self.root / "empty.json"
        empty.write_text(
            json.dumps({"templates": []}), encoding="utf-8"
        )
        result = check(empty, "preflight_signoff_batch_empty")
        self.assertIsInstance(result["elapsedMs"], int)

    def test_cli_parser_accepts_batch_signoff_and_excel_chunk_size(self):
        from workpaper_quickfill import cli

        parser = cli.build_parser()
        repeated = parser.parse_args(
            [
                "preflight-signoff",
                "--template",
                "a.xlsx",
                "--template",
                "b.xlsx",
                "--compact",
            ]
        )
        self.assertEqual(repeated.subcommand, "preflight-signoff")
        self.assertEqual(repeated.template, ["a.xlsx", "b.xlsx"])
        self.assertTrue(repeated.compact)
        self.assertIsNone(repeated.manifest)

        single = parser.parse_args(
            ["preflight-signoff", "--template", "a.xlsx"]
        )
        self.assertEqual(single.template, ["a.xlsx"])
        manifest = parser.parse_args(
            ["preflight-signoff", "--manifest", "jobs.json"]
        )
        self.assertEqual(manifest.subcommand, "preflight-signoff")
        self.assertEqual(manifest.manifest, "jobs.json")
        self.assertIsNone(manifest.template)

        batch = parser.parse_args(
            [
                "fill-batch",
                "--manifest",
                "jobs.json",
                "--excel-chunk-size",
                "10",
            ]
        )
        self.assertEqual(batch.subcommand, "fill-batch")
        self.assertEqual(batch.manifest, "jobs.json")
        self.assertEqual(batch.excel_chunk_size, 10)
        default = parser.parse_args(
            ["fill-batch", "--manifest", "jobs.json"]
        )
        self.assertIsNone(default.excel_chunk_size)

    def test_cli_preflight_signoff_batch_dispatches_compact(self):
        from workpaper_quickfill import cli

        second = self.root / "second.xlsx"
        second.write_bytes(b"read-only-mock-workbook")
        payload = _describe(
            curly=["Sheet1!A1"], blank_errors={"Sheet1!A1": "#NAME?"}
        )
        stdout = io.StringIO()
        with patch.object(
            signoff.subjects, "describe", return_value=payload
        ), redirect_stdout(stdout):
            code = cli.main(
                [
                    "preflight-signoff",
                    "--template",
                    str(self.template),
                    "--template",
                    str(second),
                    "--compact",
                ]
            )
        self.assertEqual(code, 0)
        text = stdout.getvalue()
        self.assertEqual(text.count("\n"), 1)
        parsed = json.loads(text)
        self.assertEqual(parsed["command"], "preflight-signoff-batch")
        self.assertEqual(parsed["total"], 2)
        self.assertEqual(parsed["passedCount"], 2)


if __name__ == "__main__":
    unittest.main()
