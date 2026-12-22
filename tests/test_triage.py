"""Deterministic, non-COM tests for the read-only R15 triage planner."""

from __future__ import annotations

import argparse
import copy
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from workpaper_quickfill import cli, triage
from workpaper_quickfill.errors import _FillError

ROOT = Path(__file__).resolve().parents[1]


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
    tables=None,
    toc=None,
    name="EA 货币资金（新准则）.xlsx",
    code="EA",
):
    payload = {
        "command": "subjects",
        "passed": True,
        "templateId": "0123456789ab",
        "code": code,
        "name": name,
        "tables": copy.deepcopy(tables) if tables is not None else {},
        "toc": copy.deepcopy(toc) if toc is not None else {},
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


def _full_passed_payload(**kwargs):
    return _describe(
        status="full-passed",
        full_delivery={"attempted": True, "passed": True},
        blank_errors={},
        **kwargs,
    )


def _p2_payload():
    return _describe(
        curly=["Sheet1!A1", "Sheet1!B2"],
        blank_errors={"Sheet1!A1": "#NAME?", "Sheet1!B2": "#NAME?"},
    )


def _p5_payload():
    return _describe(
        curly=["Sheet1!A1"],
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


class TriageTemplateTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def run_one(
        self,
        payload,
        *,
        policy="strict",
        repaired_out_dir=None,
        filename="template.xlsx",
    ):
        path = self.root / filename
        path.write_bytes(b"read-only-mock-workbook")
        with patch.object(
            triage.subjects, "describe", return_value=payload
        ) as mocked:
            result = triage.triage_templates(
                [str(path)],
                policy=policy,
                repaired_out_dir=repaired_out_dir,
            )
        mocked.assert_called_once_with(str(path))
        return result, result["results"][0], path

    # (1) full-passed + input capabilities --------------------------------
    def test_full_passed_routes_direct_fill_under_both_policies(self):
        payload = _full_passed_payload(
            tables={
                "审定表": {
                    "ranges": [[2, 5, "A,B,C", ["C2", "D", "E", "借", "F", "G"]]],
                    "journal": {"column": "C", "rows": [3], "check": "D"},
                },
                "明细表": {"ranges": [[1, 3, "A,B", None]]},
            },
            toc={"periodEnd": "F3", "company": "C5"},
        )
        for policy in ("strict", "repair-quotes"):
            with self.subTest(policy=policy):
                result, item, _path = self.run_one(payload, policy=policy)
                self.assertEqual(result["command"], "triage")
                self.assertTrue(result["passed"])
                self.assertEqual(result["exitCode"], 0)
                self.assertEqual(item["route"], "direct_fill")
                self.assertTrue(item["passed"])
                self.assertEqual(item["verifySnippet"], {
                    "allowExistingPlaceholders": True,
                    "acceptedExistingErrors": [],
                })
                self.assertEqual(
                    item["inputCapabilities"],
                    {
                        "balance": True,
                        "journal": True,
                        "fields": True,
                        "tocFields": ["company", "periodEnd"],
                        "tableCount": 2,
                    },
                )
                self.assertEqual(
                    item["summary"],
                    {
                        "blankErrorCount": 0,
                        "curlyQuoteCount": 0,
                        "recommendedSignoffCount": 0,
                        "resolvedByQuoteRepairCount": 0,
                        "manualReviewCount": 0,
                    },
                )
                self.assertEqual(
                    set(result["routeCounts"]),
                    set(triage.ROUTE_KEYS),
                )

    def test_input_capabilities_default_false_without_tables(self):
        _result, item, _path = self.run_one(_full_passed_payload())
        self.assertEqual(
            item["inputCapabilities"],
            {
                "balance": False,
                "journal": False,
                "fields": False,
                "tocFields": [],
                "tableCount": 0,
            },
        )

    # (2) P2 original / repaired -----------------------------------------
    def test_p2_original_is_signoff_then_fill_under_strict(self):
        result, item, _path = self.run_one(_p2_payload(), policy="strict")
        self.assertEqual(item["route"], "signoff_then_fill")
        self.assertTrue(item["canClearWithSignoffOnly"])
        self.assertEqual(result["routeCounts"]["signoff_then_fill"], 1)
        self.assertEqual(result["routeCounts"]["repair_quotes_then_fill"], 0)
        self.assertEqual(
            item["verifySnippet"],
            {
                "allowExistingPlaceholders": True,
                "acceptedExistingErrors": [
                    {"location": "Sheet1!A1", "errorValue": "#NAME?"},
                    {"location": "Sheet1!B2", "errorValue": "#NAME?"},
                ],
            },
        )

    def test_p2_original_is_repair_quotes_then_fill_under_repair_policy(self):
        result, item, path = self.run_one(
            _p2_payload(), policy="repair-quotes"
        )
        self.assertEqual(item["route"], "repair_quotes_then_fill")
        self.assertEqual(item["verifySnippet"], {
            "allowExistingPlaceholders": True,
            "acceptedExistingErrors": [],
        })
        self.assertTrue(item.get("projectedAfterRepairQuotes"))
        self.assertEqual(result["repairManifest"], {"templates": [str(path)]})
        self.assertEqual(result["repairManifestWarnings"], [])
        self.assertEqual(result["routeCounts"]["repair_quotes_then_fill"], 1)

    def test_p2_repaired_copy_is_direct_fill_under_both_policies(self):
        payload = _describe(
            blank_errors={"Sheet1!A1": "#NAME?"},
            quote_repaired_copy=True,
            repaired_locations=["Sheet1!A1"],
        )
        for policy in ("strict", "repair-quotes"):
            with self.subTest(policy=policy):
                _result, item, _path = self.run_one(payload, policy=policy)
                self.assertEqual(item["route"], "direct_fill")
                self.assertTrue(item["quoteRepairedCopy"])
                self.assertEqual(len(item["resolvedByQuoteRepair"]), 1)
                self.assertEqual(item["summary"]["resolvedByQuoteRepairCount"], 1)
                self.assertEqual(item["verifySnippet"], {
                    "allowExistingPlaceholders": True,
                    "acceptedExistingErrors": [],
                })

    # (3) P5 original / repaired -----------------------------------------
    def test_p5_original_is_signoff_then_fill_under_strict(self):
        _result, item, _path = self.run_one(_p5_payload(), policy="strict")
        self.assertEqual(item["route"], "signoff_then_fill")
        self.assertEqual(
            [entry["location"] for entry in item["recommendedSignoff"]],
            ["Sheet1!A1", "Sheet1!B2", "Sheet1!C3"],
        )
        self.assertEqual(
            item["verifySnippet"]["acceptedExistingErrors"],
            [
                {"location": "Sheet1!A1", "errorValue": "#NAME?"},
                {"location": "Sheet1!B2", "errorValue": "#NAME?"},
                {"location": "Sheet1!C3", "errorValue": "#NAME?"},
            ],
        )

    def test_p5_original_projects_only_external_signoff_after_repair(self):
        result, item, _path = self.run_one(
            _p5_payload(), policy="repair-quotes"
        )
        self.assertEqual(item["route"], "repair_quotes_and_signoff_then_fill")
        expected = {
            "allowExistingPlaceholders": True,
            "acceptedExistingErrors": [
                {"location": "Sheet1!B2", "errorValue": "#NAME?"},
                {"location": "Sheet1!C3", "errorValue": "#NAME?"},
            ],
        }
        self.assertTrue(item["projectedAfterRepairQuotes"])
        self.assertEqual(item["projectedVerifySnippet"], expected)
        self.assertEqual(item["verifySnippet"], expected)
        self.assertEqual(result["routeCounts"]["repair_quotes_and_signoff_then_fill"], 1)
        self.assertEqual(len(item["nextSteps"]), 3)
        joined = " ".join(item["nextSteps"])
        self.assertIn("repair-quotes", joined)
        self.assertIn("preflight-signoff", joined)
        self.assertIn("SHA-256", joined)
        self.assertIn("fill", joined)
        self.assertEqual(len(result["repairManifest"]["templates"]), 1)

    def test_p5_repaired_copy_still_needs_external_signoff(self):
        payload = _describe(
            direct=[
                {
                    "sheet": "Sheet1",
                    "cell": "B2",
                    "error": "#NAME?",
                    "functions": ["_xll.foo"],
                }
            ],
            blank_errors={"Sheet1!A1": "#NAME?", "Sheet1!B2": "#NAME?"},
            quote_repaired_copy=True,
            repaired_locations=["Sheet1!A1"],
        )
        for policy in ("strict", "repair-quotes"):
            with self.subTest(policy=policy):
                _result, item, _path = self.run_one(payload, policy=policy)
                self.assertEqual(item["route"], "signoff_then_fill")
                self.assertEqual(
                    item["verifySnippet"],
                    {
                        "allowExistingPlaceholders": True,
                        "acceptedExistingErrors": [
                            {"location": "Sheet1!B2", "errorValue": "#NAME?"}
                        ],
                    },
                )

    # (4) manual_review_required variants --------------------------------
    def test_tier2_hj_manual_review_marks_repair_quotes_helpful(self):
        payload = _describe(
            curly=["Sheet1!A1"],
            direct=[
                {
                    "sheet": "Sheet1",
                    "cell": "B2",
                    "error": "#NAME?",
                    "functions": ["_xll.cw_mapdesc"],
                }
            ],
            blank_errors={
                "Sheet1!A1": "#NAME?",
                "Sheet1!B2": "#NAME?",
                "Sheet1!C3": "#N/A",
            },
            name="HJ 营业外收入.xlsx",
            code="HJ",
        )
        result, item, _path = self.run_one(payload, policy="repair-quotes")
        self.assertEqual(item["route"], "manual_review_required")
        self.assertTrue(item.get("repairQuotesHelpful"))
        self.assertEqual(item["verifySnippet"], None)
        self.assertEqual(item["summary"]["manualReviewCount"], 1)
        self.assertEqual(result["routeCounts"]["manual_review_required"], 1)

        _strict_result, strict_item, _path = self.run_one(
            payload, policy="strict"
        )
        self.assertEqual(strict_item["route"], "manual_review_required")
        self.assertNotIn("repairQuotesHelpful", strict_item)

    def test_tier3_ref_error_is_manual_review_required(self):
        payload = _describe(
            actual=["Sheet1!B2"],
            blank_errors={"Sheet1!B2": "#REF!"},
            name="Tier 3 模板.xlsx",
        )
        for policy in ("strict", "repair-quotes"):
            with self.subTest(policy=policy):
                _result, item, _path = self.run_one(payload, policy=policy)
                self.assertEqual(item["route"], "manual_review_required")
                self.assertFalse(item["canClearWithSignoffOnly"])
                self.assertEqual(item["verifySnippet"], None)
                self.assertNotIn("repairQuotesHelpful", item)
                reasons = {
                    entry["reason"] for entry in item["manualReviewRequired"]
                }
                self.assertIn("broken_ref_actual", reasons)

    def test_hn_je_full_delivery_block_is_manual_review_required(self):
        for name in ("HN 营业收入.xlsx", "JE 所得税费用.xlsx"):
            with self.subTest(name=name):
                payload = _describe(
                    curly=["Sheet1!A1"],
                    blank_errors={"Sheet1!A1": "#NAME?"},
                    full_delivery={
                        "attempted": True,
                        "passed": False,
                        "reason": "sum_range_truncated",
                    },
                    name=name,
                )
                _result, item, _path = self.run_one(payload, policy="strict")
                self.assertEqual(item["route"], "manual_review_required")
                locations = {
                    entry["location"] for entry in item["manualReviewRequired"]
                }
                self.assertIn("fullDelivery", locations)

    # (5) failure isolation and single describe call ---------------------
    def test_missing_unregistered_and_unsupported_templates_are_isolated(self):
        valid = self.root / "valid.xlsx"
        tampered = self.root / "tampered.xlsx"
        text = self.root / "notes.txt"
        valid.write_bytes(b"mock")
        tampered.write_bytes(b"mock")
        text.write_text("not a workbook", "utf8")
        missing = self.root / "missing.xlsx"

        def fake_describe(path):
            if path.endswith("tampered.xlsx"):
                raise _FillError(
                    "subject_invalid",
                    "模板与登记的 2024 原版不一致，请先核实版本和输入区域。",
                )
            return _full_passed_payload()

        with patch.object(
            triage.subjects, "describe", side_effect=fake_describe
        ) as mocked:
            result = triage.triage_templates(
                [str(missing), str(valid), str(tampered), str(text)]
            )

        self.assertEqual(mocked.call_count, 2)
        self.assertEqual(
            [call.args[0] for call in mocked.call_args_list],
            [str(valid), str(tampered)],
        )
        self.assertFalse(result["passed"])
        self.assertEqual(result["exitCode"], 2)
        self.assertEqual(result["total"], 4)
        self.assertEqual(result["passedCount"], 1)
        self.assertEqual(result["failedCount"], 3)
        self.assertEqual(result["routeCounts"]["manual_review_required"], 3)
        self.assertEqual(result["routeCounts"]["direct_fill"], 1)

        by_template = {item["template"]: item for item in result["results"]}
        self.assertEqual(
            by_template[str(missing)]["failures"][0]["type"],
            "template_not_found",
        )
        self.assertEqual(
            by_template[str(tampered)]["failures"][0]["type"],
            "subject_invalid",
        )
        self.assertEqual(
            by_template[str(text)]["failures"][0]["type"],
            "unsupported_template",
        )
        for template in (str(missing), str(tampered), str(text)):
            item = by_template[template]
            self.assertFalse(item["passed"])
            self.assertEqual(item["exitCode"], 2)
            self.assertEqual(item["route"], "manual_review_required")
            self.assertEqual(item["verifySnippet"], None)
        self.assertTrue(by_template[str(valid)]["passed"])

    def test_each_template_is_described_exactly_once(self):
        paths = [self.root / "one.xlsx", self.root / "two.xlsx"]
        for path in paths:
            path.write_bytes(b"mock")
        with patch.object(
            triage.subjects, "describe", return_value=_full_passed_payload()
        ) as mocked:
            result = triage.triage_templates([str(path) for path in paths])
        self.assertEqual(result["passed"], True)
        self.assertEqual(mocked.call_count, 2)
        self.assertEqual(
            [call.args[0] for call in mocked.call_args_list],
            [str(path) for path in paths],
        )

    # (6) argument validation --------------------------------------------
    def test_invalid_policy_and_empty_templates_return_canonical_failures(self):
        template = self.root / "template.xlsx"
        template.write_bytes(b"mock")
        invalid = triage.triage_templates([str(template)], policy="unknown")
        self.assertEqual(invalid["command"], "triage")
        self.assertFalse(invalid["passed"])
        self.assertEqual(invalid["exitCode"], 2)
        self.assertEqual(invalid["failures"][0]["type"], "triage_policy_invalid")
        self.assertEqual(set(invalid["routeCounts"]), set(triage.ROUTE_KEYS))
        for value in ([], None, "template.xlsx", 42):
            with self.subTest(value=value):
                empty = triage.triage_templates(value)
                self.assertEqual(empty["command"], "triage")
                self.assertFalse(empty["passed"])
                self.assertEqual(empty["exitCode"], 2)
                self.assertEqual(empty["failures"][0]["type"], "triage_empty")


class TriageInputSourceTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def test_dir_scan_recurses_sorts_and_skips_excel_lock_files(self):
        templates = self.root / "templates"
        (templates / "sub").mkdir(parents=True)
        for relative in ("a.xlsx", "b.xlsm", "sub/c.xlsx", "~$locked.xlsx"):
            (templates / relative).write_bytes(b"mock")
        (templates / "notes.txt").write_text("x", "utf8")
        args = argparse.Namespace(
            template=None,
            dir=str(templates),
            manifest=None,
            policy="strict",
            repaired_out_dir=None,
        )
        with patch.object(
            triage.subjects, "describe", return_value=_full_passed_payload()
        ) as mocked:
            result = triage.triage_from_args(args)
        self.assertTrue(result["passed"])
        self.assertEqual(result["total"], 3)
        self.assertEqual(mocked.call_count, 3)
        self.assertEqual(
            [Path(item["template"]).name for item in result["results"]],
            ["a.xlsx", "b.xlsm", "c.xlsx"],
        )

    def test_manifest_three_shapes_resolve_relative_paths(self):
        tpls = self.root / "tpls"
        manifests = self.root / "manifests"
        tpls.mkdir()
        manifests.mkdir()
        first = tpls / "first.xlsx"
        second = tpls / "second.xlsx"
        first.write_bytes(b"mock")
        second.write_bytes(b"mock")
        forms = {
            "templates": {
                "templates": ["../tpls/first.xlsx", "../tpls/second.xlsx"]
            },
            "jobs": {
                "jobs": [
                    {"template": "../tpls/first.xlsx"},
                    {"template": "../tpls/second.xlsx"},
                ]
            },
            "array": [
                {"template": "../tpls/first.xlsx"},
                "../tpls/second.xlsx",
            ],
        }
        for name, content in forms.items():
            with self.subTest(shape=name):
                manifest = manifests / f"{name}.json"
                manifest.write_text(
                    json.dumps(content, ensure_ascii=False), "utf8"
                )
                args = argparse.Namespace(
                    template=None,
                    dir=None,
                    manifest=str(manifest),
                    policy="strict",
                    repaired_out_dir=None,
                )
                with patch.object(
                    triage.subjects,
                    "describe",
                    return_value=_full_passed_payload(),
                ):
                    result = triage.triage_from_args(args)
                self.assertTrue(result["passed"])
                self.assertEqual(
                    [item["template"] for item in result["results"]],
                    [str(first.resolve()), str(second.resolve())],
                )

    def test_sources_merge_template_then_dir_then_manifest_with_dedupe(self):
        a = self.root / "a.xlsx"
        b = self.root / "b.xlsx"
        c = self.root / "c.xlsx"
        for path in (a, b, c):
            path.write_bytes(b"mock")
        manifest = self.root / "manifest.json"
        manifest.write_text(
            json.dumps({"templates": ["c.xlsx", "a.xlsx"]}), "utf8"
        )
        args = argparse.Namespace(
            template=[str(b)],
            dir=str(self.root),
            manifest=str(manifest),
            policy="strict",
            repaired_out_dir=None,
        )
        with patch.object(
            triage.subjects, "describe", return_value=_full_passed_payload()
        ) as mocked:
            result = triage.triage_from_args(args)
        self.assertTrue(result["passed"])
        self.assertEqual(
            [Path(item["template"]).name for item in result["results"]],
            ["b.xlsx", "a.xlsx", "c.xlsx"],
        )
        self.assertEqual(mocked.call_count, 3)

    def test_input_and_manifest_failures_return_exit_2(self):
        template = self.root / "template.xlsx"
        template.write_bytes(b"mock")

        def check(args, expected_type):
            result = triage.triage_from_args(args)
            self.assertEqual(result["command"], "triage")
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertEqual(result["failures"][0]["type"], expected_type)
            self.assertEqual(set(result["routeCounts"]), set(triage.ROUTE_KEYS))
            return result

        check(
            argparse.Namespace(
                template=None,
                dir=None,
                manifest=None,
                policy="strict",
                repaired_out_dir=None,
            ),
            "triage_input_missing",
        )
        check(
            argparse.Namespace(
                template=None,
                dir=str(self.root / "no-such-dir"),
                manifest=None,
                policy="strict",
                repaired_out_dir=None,
            ),
            "triage_dir_missing",
        )
        notes = self.root / "notes.txt"
        notes.write_text("x", "utf8")
        check(
            argparse.Namespace(
                template=None,
                dir=str(notes),
                manifest=None,
                policy="strict",
                repaired_out_dir=None,
            ),
            "triage_dir_missing",
        )
        check(
            argparse.Namespace(
                template=None,
                dir=None,
                manifest=str(self.root / "missing.json"),
                policy="strict",
                repaired_out_dir=None,
            ),
            "triage_manifest_missing",
        )
        invalid_cases = {
            "bad-json.json": "{not json",
            "wrong-shape.json": json.dumps({"unexpected": []}),
            "bad-entries.json": json.dumps({"templates": [{"template": ""}]}),
            "scalar.json": json.dumps("x"),
        }
        for name, content in invalid_cases.items():
            path = self.root / name
            path.write_text(content, "utf8")
            with self.subTest(manifest=name):
                check(
                    argparse.Namespace(
                        template=None,
                        dir=None,
                        manifest=str(path),
                        policy="strict",
                        repaired_out_dir=None,
                    ),
                    "triage_manifest_invalid",
                )

    def test_invalid_policy_from_args_fails_fast(self):
        args = argparse.Namespace(
            template=[str(self.root / "template.xlsx")],
            dir=None,
            manifest=None,
            policy="loose",
            repaired_out_dir=None,
        )
        result = triage.triage_from_args(args)
        self.assertEqual(result["exitCode"], 2)
        self.assertEqual(result["failures"][0]["type"], "triage_policy_invalid")


class TriageRepairPlanTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def _write(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(b"mock")

    def test_repaired_out_dir_builds_plan_without_creating_directory(self):
        template = self.root / "templates" / "P2 模板.xlsx"
        self._write(template)
        out_dir = self.root / "repaired" / "nested"
        with patch.object(
            triage.subjects, "describe", return_value=_p2_payload()
        ):
            result = triage.triage_templates(
                [str(template)],
                policy="repair-quotes",
                repaired_out_dir=str(out_dir),
            )
        self.assertEqual(
            result["repairManifest"],
            {
                "jobs": [
                    {
                        "template": str(template),
                        "out": str(out_dir / "P2 模板.xlsx"),
                    }
                ]
            },
        )
        self.assertEqual(result["repairManifestWarnings"], [])
        self.assertFalse(out_dir.exists())
        self.assertFalse((self.root / "repaired").exists())
        self.assertEqual(
            [path for path in self.root.rglob("*") if path.is_file()],
            [template],
        )

    def test_name_collision_is_reported_not_silently_overwritten(self):
        first = self.root / "one" / "same.xlsx"
        second = self.root / "two" / "same.xlsx"
        self._write(first)
        self._write(second)
        out_dir = self.root / "out"
        with patch.object(
            triage.subjects, "describe", return_value=_p2_payload()
        ):
            result = triage.triage_templates(
                [str(first), str(second)],
                policy="repair-quotes",
                repaired_out_dir=str(out_dir),
            )
        manifest = result["repairManifest"]
        self.assertEqual(len(manifest["jobs"]), 2)
        self.assertEqual(
            {job["out"] for job in manifest["jobs"]},
            {str(out_dir / "same.xlsx")},
        )
        warnings = result["repairManifestWarnings"]
        self.assertEqual(len(warnings), 1)
        self.assertEqual(warnings[0]["type"], "repair_manifest_name_collision")
        self.assertEqual(
            set(warnings[0]["templates"]), {str(first), str(second)}
        )
        self.assertIn("未自动覆盖", warnings[0]["message"])
        self.assertFalse(out_dir.exists())

    def test_repair_manifest_without_out_dir_only_lists_templates(self):
        template = self.root / "P2.xlsx"
        self._write(template)
        with patch.object(
            triage.subjects, "describe", return_value=_p2_payload()
        ):
            result = triage.triage_templates(
                [str(template)], policy="repair-quotes"
            )
        self.assertEqual(
            result["repairManifest"], {"templates": [str(template)]}
        )


class TriageCliTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def test_parser_accepts_triage_arguments(self):
        parser = cli.build_parser()
        args = parser.parse_args(
            [
                "triage",
                "--template",
                "a.xlsx",
                "--template",
                "b.xlsx",
                "--dir",
                "templates",
                "--manifest",
                "manifest.json",
                "--policy",
                "repair-quotes",
                "--repaired-out-dir",
                "work/repaired",
                "--compact",
            ]
        )
        self.assertEqual(args.subcommand, "triage")
        self.assertEqual(args.template, ["a.xlsx", "b.xlsx"])
        self.assertEqual(args.dir, "templates")
        self.assertEqual(args.manifest, "manifest.json")
        self.assertEqual(args.policy, "repair-quotes")
        self.assertEqual(args.repaired_out_dir, "work/repaired")
        self.assertTrue(args.compact)

    def test_cli_compact_end_to_end_emits_single_line_plan(self):
        template = self.root / "P2.xlsx"
        template.write_bytes(b"mock")
        out_dir = self.root / "repaired"
        stdout = io.StringIO()
        with patch.object(
            triage.subjects, "describe", return_value=_p2_payload()
        ):
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "triage",
                        "--template",
                        str(template),
                        "--policy",
                        "repair-quotes",
                        "--repaired-out-dir",
                        str(out_dir),
                        "--compact",
                    ]
                )
        text = stdout.getvalue()
        self.assertEqual(code, 0)
        self.assertEqual(text.count("\n"), 1)
        self.assertTrue(text.endswith("\n"))
        payload = json.loads(text)
        self.assertEqual(payload["command"], "triage")
        self.assertEqual(payload["policy"], "repair-quotes")
        self.assertEqual(payload["results"][0]["route"], "repair_quotes_then_fill")
        self.assertEqual(
            payload["repairManifest"]["jobs"][0]["out"],
            str(out_dir / "P2.xlsx"),
        )
        self.assertFalse(out_dir.exists())

    def test_subjects_compact_does_not_import_triage(self):
        script = """
import contextlib
import io
import json
import runpy
import sys

sys.argv = ["quickfill.py", "subjects", "--compact"]
buffer = io.StringIO()
with contextlib.redirect_stdout(buffer):
    try:
        runpy.run_path("quickfill.py", run_name="__main__")
    except SystemExit as exc:
        code = exc.code
    else:
        code = 0
heavy = [
    name for name in (
        "openpyxl",
        "workpaper_quickfill.triage",
        "workpaper_quickfill.preflight_signoff",
        "workpaper_quickfill.quote_repair",
        "workpaper_quickfill.batch_fill",
    ) if name in sys.modules
]
print(json.dumps({
    "code": code,
    "heavy": heavy,
    "payload": json.loads(buffer.getvalue()),
}))
"""
        env = dict(os.environ)
        env.update(PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
        completed = subprocess.run(
            [sys.executable, "-B", "-c", script],
            cwd=ROOT,
            capture_output=True,
            text=True,
            encoding="utf-8",
            env=env,
            timeout=60,
        )
        self.assertEqual(completed.returncode, 0, completed.stderr)
        summary = json.loads(completed.stdout)
        self.assertEqual(summary["code"], 0)
        self.assertEqual(summary["heavy"], [])
        self.assertEqual(summary["payload"]["command"], "subjects")


if __name__ == "__main__":
    unittest.main()
