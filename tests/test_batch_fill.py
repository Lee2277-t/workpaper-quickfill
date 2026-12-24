"""Deterministic tests for multi-workbook filling without desktop Excel."""

from __future__ import annotations

import hashlib
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from datetime import date, datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from workpaper_quickfill import batch_fill
from workpaper_quickfill.batch_fill import (
    _resolve_manifest_item_paths,
    fill_excel_batch,
    fill_excel_batch_from_args,
)
from workpaper_quickfill.cli import build_parser, main as cli_main
from workpaper_quickfill.excel_fill import fill_excel
from workpaper_quickfill.expense_fill import fill_expense
from workpaper_quickfill.runner import ProcessResult
from workpaper_quickfill.runner import run_process as real_run_process


ROOT = Path(__file__).resolve().parents[1]
VERIFIER = Path(
    os.environ.get("WORKPAPER_VERIFIER_HOME", ROOT.parent / "workpaper-verifier")
)
VERIFIER_READY = (VERIFIER / "audit_verify.py").is_file() and (
    VERIFIER / "excel_batch.ps1"
).is_file()

LAYOUT = {
    "name": "测试",
    "code": "FG",
    "toc": {},
    "tables": {
        "明细表": {
            "columns": {"B": "项目", "C": "期初", "D": "借方", "E": "贷方"},
            "ranges": [[6, 6, "B,C,D,E", "CDEF贷"]],
            "labels": {},
        }
    },
}
TEMPLATE_ID = "abcdef123456"


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _subject_fixture(
    root: Path,
    *,
    out: Path | None = None,
    error_cell: bool = False,
    placeholder: bool = False,
    accepted_error: bool = False,
) -> dict[str, Path]:
    root.mkdir(parents=True, exist_ok=True)
    template = root / "template.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "明细表"
    if error_cell:
        sheet["A1"] = "#NAME?"
    if placeholder:
        sheet["A2"] = "请填写"
    book.save(template)

    data = root / "data.xlsx"
    source = Workbook()
    ws = source.active
    ws.append(
        [
            "科目编码",
            "科目名称",
            "",
            "币种",
            "期初余额",
            "期初余额",
            "本期借方",
            "本期贷方",
            "期末余额",
            "期末余额",
        ]
    )
    ws.append(
        [
            "科目编码",
            "科目名称",
            "",
            "币种",
            "借方",
            "贷方",
            "本期借方",
            "本期贷方",
            "借方",
            "贷方",
        ]
    )
    ws.append([2221, "应交税费", "", "人民币", None, 100, 30, 40, None, 110])
    source.save(data)

    profile_data = {
        "kind": "subject",
        "subject": "FG",
        "templateId": TEMPLATE_ID,
        "entries": [
            {
                "sheet": "明细表",
                "row": 6,
                "balance": {"code": "2221", "name": "应交税费"},
            }
        ],
    }
    if accepted_error:
        profile_data["verify"] = {
            "acceptedExistingErrors": [
                {"location": "明细表!A1", "errorValue": "#NAME?"}
            ]
        }
    profile = root / "profile.json"
    profile.write_text(
        json.dumps(profile_data, ensure_ascii=False), encoding="utf-8"
    )
    return {
        "template": template,
        "data": data,
        "profile": profile,
        "out": (root / "out.xlsx") if out is None else out,
    }


def _cells_fixture(
    root: Path,
    *,
    out: Path | None = None,
    mode: str = "fixed",
    placeholder: bool = False,
    overflow: bool = False,
    recalc: bool = False,
) -> dict[str, Path]:
    root.mkdir(parents=True, exist_ok=True)
    template = root / "template.xlsx"
    book = Workbook()
    target = book.active
    target.title = "目标"
    target["A1"].number_format = "yyyy-mm-dd"
    detail = book.create_sheet("明细")
    detail["B2"].number_format = "yyyy-mm-dd"
    detail["B3"].number_format = "yyyy-mm-dd"
    if placeholder:
        target["C3"] = "请填写"
    book.save(template)
    book.close()

    data = root / "data.xlsx"
    source = Workbook()
    sheet = source.active
    sheet.title = "源"
    sheet.append(["名称", "日期"])
    sheet.append(["甲", date(2024, 12, 31)])
    sheet.append(["乙", date(2025, 1, 2)])
    source.save(data)
    source.close()

    fixed: list[dict] = []
    rows: list[dict] = []
    if mode == "fixed":
        fixed = [
            {
                "sheet": "目标",
                "cell": "A1",
                "value": "2024-12-31",
                "type": "date",
            }
        ]
    else:
        rows = [
            {
                "sheet": "明细",
                "firstDataRow": 2,
                "lastDataRow": 2 if overflow else 3,
                "columns": {"when": "日期"},
                "map": [{"target": "B", "from": "when", "type": "date"}],
            }
        ]
    profile_data = {
        "kind": "cells",
        "source": {"sheet": "源", "headerRow": 1},
        "fixed": fixed,
        "rows": rows,
    }
    if recalc:
        profile_data["verify"] = {"recalc": True}
    profile = root / "profile.json"
    profile.write_text(
        json.dumps(profile_data, ensure_ascii=False), encoding="utf-8"
    )
    return {
        "template": template,
        "data": data,
        "profile": profile,
        "out": (root / "out.xlsx") if out is None else out,
    }


def _cells_comparable(result: dict) -> dict:
    verification = result.get("verification") or {}
    fill = result.get("fill") or {}
    return {
        "passed": result.get("passed"),
        "exitCode": result.get("exitCode"),
        "kind": result.get("kind"),
        "plan": result.get("plan"),
        "fill": {
            key: fill.get(key)
            for key in (
                "attempted",
                "engine",
                "succeeded",
                "plannedCells",
                "writtenCells",
                "verifiedCells",
                "sheetCounts",
            )
        },
        "checks": verification.get("checks"),
        "verificationFailures": verification.get("failures"),
        "verificationWarnings": verification.get("warnings"),
        "verificationPassed": verification.get("passed"),
        "failures": result.get("failures"),
        "warnings": result.get("warnings"),
    }


def _write_plan_jobs(manifest: dict) -> list[dict]:
    results = []
    for job in manifest["jobs"]:
        book = load_workbook(job["templatePath"])
        count = 0
        for task in job.get("sheets") or []:
            for row in task["plan"]:
                for cell in row["cells"]:
                    book[task["sheet"]].cell(
                        row["row"] + 1, cell["col"] + 1, cell["value"]
                    )
                    count += 1
        if "明细表" in book.sheetnames:
            sheet = book["明细表"]
            if (
                sheet["C6"].value is not None
                and sheet["D6"].value is not None
                and sheet["E6"].value is not None
            ):
                # The synthetic formula-total cell is normally recalculated by
                # Excel; openpyxl cannot store a cached formula result.
                sheet["F6"] = (
                    sheet["C6"].value
                    - sheet["D6"].value
                    + sheet["E6"].value
                )
        book.save(job["outputPath"])
        results.append(
            {
                "ok": True,
                "writtenCells": count,
                "errorCount": 0,
                "formulaCount": 0,
            }
        )
    return results


def _verification_checks(*, error: bool = False) -> dict:
    checks = {
        name: {"checked": True, "passed": True}
        for name in (
            "formulaPreservation",
            "vbaMacro",
            "excelErrors",
            "sumRanges",
            "placeholders",
            "staleYear",
            "cutoffTrailingDates",
            "tieout",
        )
    }
    checks["excelErrors"] = {
        "checked": True,
        "passed": not error,
        "errorCount": 1 if error else 0,
    }
    checks["placeholders"] = {"checked": True, "passed": True, "hitCount": 0}
    return checks


def _verify_job_report(job: dict, **overrides) -> dict:
    """Build one report in the real ``verify-batch --full-results`` shape."""

    template = job.get("template")
    report = {
        "delivered": str(Path(job["delivered"]).resolve()),
        "template": str(Path(template).resolve()) if template else None,
        "passed": True,
        "exitCode": 0,
        "checks": _verification_checks(),
        "failures": [],
        "warnings": [],
    }
    report.update(overrides)
    return report


def _comparable(result: dict) -> dict:
    return {
        "passed": result.get("passed"),
        "exitCode": result.get("exitCode"),
        "kind": result.get("kind"),
        "plan": result.get("plan"),
        "checks": (result.get("verification") or {}).get("checks"),
        "verificationFailures": (result.get("verification") or {}).get(
            "failures"
        ),
        "verificationEffective": result.get("verificationEffective"),
        "assessment": result.get("assessment"),
        "failures": result.get("failures"),
    }


class MixedBatchIsolationTests(unittest.TestCase):
    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_mixed_jobs_are_isolated_and_tools_run_once(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            good = _subject_fixture(root / "good")
            duplicate = root / "duplicate.xlsx"
            dup_a = _subject_fixture(root / "dup-a", out=duplicate)
            dup_b = _subject_fixture(root / "dup-b", out=duplicate)
            rejected = _subject_fixture(
                root / "rejected", placeholder=True
            )
            rejected["out"].write_bytes(b"prior-delivery")
            old_sha = _sha256(rejected["out"])
            jobs = [
                good,
                {
                    "template": good["template"],
                    "data": root / "missing-data.xlsx",
                    "out": root / "plan-failure.xlsx",
                    "profile": good["profile"],
                },
                dup_a,
                dup_b,
                rejected,
            ]
            calls: list[list[str]] = []

            def fake_process(command):
                calls.append(list(command))
                if "fill-batch" in command:
                    manifest = json.loads(
                        Path(command[-1]).read_text(encoding="utf-8")
                    )
                    return ProcessResult(
                        0,
                        json.dumps({"results": _write_plan_jobs(manifest)}),
                        "",
                        command,
                    )
                return real_run_process(command)

            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=(TEMPLATE_ID, LAYOUT),
            ), patch.object(
                batch_fill, "run_process", side_effect=fake_process
            ), patch.object(
                batch_fill, "_resolve_powershell", return_value="powershell"
            ):
                payload = fill_excel_batch(
                    jobs,
                    overwrite=True,
                    verifier=VERIFIER,
                )

            self.assertFalse(payload["passed"])
            self.assertEqual(payload["exitCode"], 1)
            self.assertEqual(payload["total"], 5)
            self.assertEqual(payload["passedCount"], 1)
            self.assertEqual(payload["failedCount"], 4)
            self.assertEqual(payload["excelBatchCalls"], 1)
            self.assertEqual(payload["verifyBatchCalls"], 1)
            fill_calls = [
                command for command in calls if "fill-batch" in command
            ]
            verify_calls = [
                command for command in calls if "verify-batch" in command
            ]
            self.assertEqual(len(fill_calls), 1)
            self.assertEqual(len(verify_calls), 1)
            self.assertIn("--full-results", verify_calls[0])

            self.assertTrue(payload["results"][0]["passed"])
            self.assertEqual(
                payload["results"][0]["out"], str(good["out"].resolve())
            )
            plan_failed = payload["results"][1]
            self.assertEqual(
                plan_failed["out"], str((root / "plan-failure.xlsx").resolve())
            )
            self.assertIn(
                "excel_expense_data_missing",
                {failure["type"] for failure in plan_failed["failures"]},
            )
            self.assertFalse(plan_failed["passed"])
            for collision_result in payload["results"][2:4]:
                self.assertEqual(
                    {
                        failure["type"]
                        for failure in collision_result["failures"]
                    },
                    {"excel_batch_duplicate_output"},
                )
                self.assertFalse(collision_result["passed"])
                self.assertEqual(collision_result["out"], str(duplicate.resolve()))
            self.assertFalse(duplicate.exists())
            rejected_result = payload["results"][4]
            self.assertEqual(rejected_result["out"], str(rejected["out"].resolve()))
            self.assertFalse(rejected_result["passed"])
            self.assertIn(
                "excel_verification_failed",
                {failure["type"] for failure in rejected_result["failures"]},
            )
            self.assertEqual(_sha256(rejected["out"]), old_sha)


class SingleBatchEquivalenceTests(unittest.TestCase):
    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_single_and_batch_match_with_real_verifier(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            good = _subject_fixture(root / "good")
            bad = _subject_fixture(root / "bad", placeholder=True)
            outputs = {
                "good-single": root / "good-single.xlsx",
                "bad-single": root / "bad-single.xlsx",
                "good-batch": root / "good-batch.xlsx",
                "bad-batch": root / "bad-batch.xlsx",
            }

            def fake_process(command):
                if "fill-batch" in command:
                    manifest = json.loads(
                        Path(command[-1]).read_text(encoding="utf-8")
                    )
                    return ProcessResult(
                        0,
                        json.dumps({"results": _write_plan_jobs(manifest)}),
                        "",
                        command,
                    )
                return real_run_process(command)

            single_patch = (
                patch(
                    "workpaper_quickfill.subjects.identify",
                    return_value=(TEMPLATE_ID, LAYOUT),
                ),
                patch(
                    "workpaper_quickfill.expense_fill.run_process",
                    side_effect=fake_process,
                ),
                patch(
                    "workpaper_quickfill.expense_fill._resolve_powershell",
                    return_value="powershell",
                ),
            )
            with single_patch[0], single_patch[1], single_patch[2]:
                good_single = fill_expense(
                    template=good["template"],
                    data=good["data"],
                    profile=good["profile"],
                    out=outputs["good-single"],
                    verifier=VERIFIER,
                )
                bad_single = fill_expense(
                    template=bad["template"],
                    data=bad["data"],
                    profile=bad["profile"],
                    out=outputs["bad-single"],
                    verifier=VERIFIER,
                )

            batch_patch = (
                patch(
                    "workpaper_quickfill.subjects.identify",
                    return_value=(TEMPLATE_ID, LAYOUT),
                ),
                patch.object(batch_fill, "run_process", side_effect=fake_process),
                patch.object(
                    batch_fill,
                    "_resolve_powershell",
                    return_value="powershell",
                ),
            )
            with batch_patch[0], batch_patch[1], batch_patch[2]:
                batch = fill_excel_batch(
                    [
                        {
                            **good,
                            "out": outputs["good-batch"],
                        },
                        {
                            **bad,
                            "out": outputs["bad-batch"],
                        },
                    ],
                    verifier=VERIFIER,
                )

            good_batch, bad_batch = batch["results"]
            self.assertTrue(good_single["passed"], good_single["failures"])
            self.assertTrue(good_batch["passed"], good_batch["failures"])
            self.assertFalse(bad_single["passed"])
            self.assertFalse(bad_batch["passed"])
            self.assertEqual(_comparable(good_single), _comparable(good_batch))
            self.assertEqual(_comparable(bad_single), _comparable(bad_batch))
            self.assertEqual(bad_single["exitCode"], 1)
            self.assertEqual(bad_batch["exitCode"], 1)
            self.assertEqual(
                bad_single["verification"]["failures"],
                bad_batch["verification"]["failures"],
            )
            self.assertEqual(
                bad_single["verificationEffective"],
                bad_batch["verificationEffective"],
            )

            single_book = load_workbook(
                outputs["good-single"], data_only=False
            )
            batch_book = load_workbook(
                outputs["good-batch"], data_only=False
            )
            try:
                for sheet in single_book.sheetnames:
                    for row in single_book[sheet].iter_rows():
                        for cell in row:
                            self.assertEqual(
                                cell.value,
                                batch_book[sheet][cell.coordinate].value,
                            )
            finally:
                single_book.close()
                batch_book.close()
            self.assertFalse(outputs["bad-single"].exists())
            self.assertFalse(outputs["bad-batch"].exists())


class AcceptedBaselineBatchTests(unittest.TestCase):
    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_accepted_error_baseline_is_bundled_into_one_manifest(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            accepted = _subject_fixture(
                root / "accepted", error_cell=True, accepted_error=True
            )
            normal = _subject_fixture(root / "normal")
            manifests: list[dict] = []
            calls = 0

            def fake_process(command):
                nonlocal calls
                calls += 1
                if "fill-batch" in command:
                    manifest = json.loads(
                        Path(command[-1]).read_text(encoding="utf-8")
                    )
                    manifests.append(manifest)
                    return ProcessResult(
                        0,
                        json.dumps({"results": _write_plan_jobs(manifest)}),
                        "",
                        command,
                    )
                verify_manifest = json.loads(
                    Path(command[command.index("--manifest") + 1]).read_text(
                        encoding="utf-8"
                    )
                )
                reports = []
                any_failed = False
                for job in verify_manifest["jobs"]:
                    delivered = Path(job["delivered"])
                    book = load_workbook(delivered, data_only=True)
                    try:
                        value = book["明细表"]["A1"].value
                    finally:
                        book.close()
                    failed = value == "#NAME?"
                    any_failed = any_failed or failed
                    reports.append(
                        {
                            "delivered": str(delivered),
                            "template": job["template"],
                            "passed": not failed,
                            "exitCode": 1 if failed else 0,
                            "checks": _verification_checks(error=failed),
                            "failures": (
                                [
                                    {
                                        "type": "excel_error",
                                        "location": "明细表!A1",
                                        "errorValue": "#NAME?",
                                    }
                                ]
                                if failed
                                else []
                            ),
                            "warnings": [],
                        }
                    )
                return ProcessResult(
                    1 if any_failed else 0,
                    json.dumps(
                        {
                            "passed": not any_failed,
                            "command": "verify-batch",
                            "total": len(reports),
                            "passedCount": len(reports)
                            - sum(1 for r in reports if not r["passed"]),
                            "failedCount": sum(
                                1 for r in reports if not r["passed"]
                            ),
                            "results": reports,
                        }
                    ),
                    "",
                    command,
                )

            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=(TEMPLATE_ID, LAYOUT),
            ), patch.object(
                batch_fill, "run_process", side_effect=fake_process
            ), patch.object(
                batch_fill, "_resolve_powershell", return_value="powershell"
            ):
                payload = fill_excel_batch(
                    [accepted, normal], verifier=VERIFIER
                )

            self.assertTrue(payload["passed"], payload["results"])
            self.assertEqual(payload["excelBatchCalls"], 1)
            self.assertEqual(payload["verifyBatchCalls"], 1)
            fill_calls = calls
            self.assertEqual(fill_calls, 2)
            self.assertEqual(len(manifests), 1)
            jobs = manifests[0]["jobs"]
            self.assertEqual(len(jobs), 3)
            self.assertEqual(jobs[0]["sheets"], [])
            self.assertTrue(jobs[0]["outputPath"].endswith("baseline.xlsx"))
            self.assertEqual(jobs[1]["templatePath"], jobs[0]["templatePath"])
            self.assertTrue(
                str(jobs[1]["outputPath"]).endswith("filled.xlsx")
            )
            self.assertTrue(
                jobs[2]["templatePath"].endswith("registered.xlsx")
            )
            self.assertTrue(
                jobs[2]["templatePath"].endswith(
                    str(Path("job_0001") / "registered.xlsx")
                )
            )
            accepted_result, normal_result = payload["results"]
            self.assertTrue(accepted_result["passed"], accepted_result["failures"])
            self.assertTrue(accepted_result["verificationEffective"]["passed"])
            self.assertFalse(accepted_result["verification"]["passed"])
            self.assertEqual(
                [
                    item["location"]
                    for item in accepted_result["verificationEffective"][
                        "acceptedExistingErrors"
                    ]
                ],
                ["明细表!A1"],
            )
            self.assertTrue(normal_result["passed"], normal_result["failures"])


class R14BatchPerformanceUpgradeTests(unittest.TestCase):
    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_shared_template_baseline_recalc_is_enqueued_once(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            first = _subject_fixture(
                root / "first", error_cell=True, accepted_error=True
            )
            second = _subject_fixture(
                root / "second", error_cell=True, accepted_error=True
            )
            second["template"] = first["template"]
            manifests: list[dict] = []

            def fake_process(command):
                if "fill-batch" in command:
                    manifest = json.loads(
                        Path(command[-1]).read_text(encoding="utf-8")
                    )
                    manifests.append(manifest)
                    return ProcessResult(
                        0,
                        json.dumps({"results": _write_plan_jobs(manifest)}),
                        "",
                        command,
                    )
                return real_run_process(command)

            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=(TEMPLATE_ID, LAYOUT),
            ), patch.object(
                batch_fill, "run_process", side_effect=fake_process
            ), patch.object(
                batch_fill, "_resolve_powershell", return_value="powershell"
            ):
                payload = fill_excel_batch([first, second], verifier=VERIFIER)

            self.assertTrue(payload["passed"], payload["results"])
            self.assertEqual(payload["excelBatchCalls"], 1)
            self.assertEqual(payload["baselineRecalcsSaved"], 1)
            self.assertEqual(len(manifests), 1)
            baseline_jobs = [
                job
                for job in manifests[0]["jobs"]
                if job.get("sheets") == []
            ]
            self.assertEqual(len(baseline_jobs), 1)
            self.assertEqual(len(manifests[0]["jobs"]), 3)
            for result in payload["results"]:
                self.assertTrue(result["passed"], result["failures"])
                self.assertTrue(result["verificationEffective"]["passed"])
                self.assertEqual(
                    [
                        item["location"]
                        for item in result["verificationEffective"][
                            "acceptedExistingErrors"
                        ]
                    ],
                    ["明细表!A1"],
                )

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_cross_chunk_baseline_reuse_and_failed_first_chunk_isolation(self):
        # Case A: chunk 1 passes -> chunk 2 reuses verified baseline (no second baseline recalc)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            first = _subject_fixture(root / "first", error_cell=True, accepted_error=True)
            second = _subject_fixture(root / "second", error_cell=True, accepted_error=True)
            second["template"] = first["template"]
            manifests: list[dict] = []

            def fake_process(command):
                if "fill-batch" in command:
                    manifest = json.loads(Path(command[-1]).read_text(encoding="utf-8"))
                    manifests.append(manifest)
                    return ProcessResult(0, json.dumps({"results": _write_plan_jobs(manifest)}), "", command)
                return real_run_process(command)

            with patch("workpaper_quickfill.subjects.identify", return_value=(TEMPLATE_ID, LAYOUT)), \
                 patch.object(batch_fill, "run_process", side_effect=fake_process), \
                 patch.object(batch_fill, "_resolve_powershell", return_value="powershell"):
                payload = fill_excel_batch([first, second], verifier=VERIFIER, excel_chunk_size=1)

            self.assertTrue(payload["passed"], payload["results"])
            self.assertEqual(payload["excelBatchCalls"], 2)
            self.assertEqual(payload["baselineRecalcsSaved"], 1)
            self.assertEqual(len([j for j in manifests[0]["jobs"] if j.get("sheets") == []]), 1)
            self.assertEqual(len([j for j in manifests[1]["jobs"] if j.get("sheets") == []]), 0)
            for result in payload["results"]:
                self.assertTrue(result["passed"], result["failures"])
                self.assertTrue(result["verificationEffective"]["passed"])

        # Case B: chunk 1 fails -> chunk 2 MUST NOT inherit unexecuted baseline; it runs its own and passes
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            first = _subject_fixture(root / "first", error_cell=True, accepted_error=True)
            second = _subject_fixture(root / "second", error_cell=True, accepted_error=True)
            second["template"] = first["template"]
            manifests_b: list[dict] = []

            def fake_fail_first(command):
                if "fill-batch" in command:
                    manifest = json.loads(Path(command[-1]).read_text(encoding="utf-8"))
                    manifests_b.append(manifest)
                    if len(manifests_b) == 1:
                        return ProcessResult(1, "", "engine failed", command)
                    return ProcessResult(0, json.dumps({"results": _write_plan_jobs(manifest)}), "", command)
                return real_run_process(command)

            with patch("workpaper_quickfill.subjects.identify", return_value=(TEMPLATE_ID, LAYOUT)), \
                 patch.object(batch_fill, "run_process", side_effect=fake_fail_first), \
                 patch.object(batch_fill, "_resolve_powershell", return_value="powershell"):
                payload_b = fill_excel_batch([first, second], verifier=VERIFIER, excel_chunk_size=1)

            self.assertFalse(payload_b["passed"])
            self.assertEqual(payload_b["baselineRecalcsSaved"], 0)
            self.assertEqual(len([j for j in manifests_b[1]["jobs"] if j.get("sheets") == []]), 1)
            self.assertFalse(payload_b["results"][0]["passed"])
            self.assertTrue(payload_b["results"][1]["passed"], payload_b["results"][1]["failures"])
            self.assertTrue(payload_b["results"][1]["verificationEffective"]["passed"])

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_excel_chunk_size_splits_serial_calls_and_matches_single_batch(
        self,
    ):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fixtures = [
                _subject_fixture(root / f"case-{index}")
                for index in range(5)
            ]
            manifests: list[dict] = []

            def fake_process(command):
                if "fill-batch" in command:
                    manifest = json.loads(
                        Path(command[-1]).read_text(encoding="utf-8")
                    )
                    manifests.append(manifest)
                    return ProcessResult(
                        0,
                        json.dumps({"results": _write_plan_jobs(manifest)}),
                        "",
                        command,
                    )
                return real_run_process(command)

            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=(TEMPLATE_ID, LAYOUT),
            ), patch.object(
                batch_fill, "run_process", side_effect=fake_process
            ), patch.object(
                batch_fill, "_resolve_powershell", return_value="powershell"
            ):
                chunked = fill_excel_batch(
                    fixtures,
                    verifier=VERIFIER,
                    excel_chunk_size=2,
                    overwrite=True,
                )
                chunk_manifests = list(manifests)
                single = fill_excel_batch(
                    fixtures,
                    verifier=VERIFIER,
                    overwrite=True,
                )

            self.assertTrue(chunked["passed"], chunked["results"])
            self.assertTrue(single["passed"], single["results"])
            self.assertEqual(chunked["excelBatchCalls"], 3)
            self.assertEqual(chunked["verifyBatchCalls"], 1)
            self.assertEqual(
                [len(manifest["jobs"]) for manifest in chunk_manifests],
                [2, 2, 1],
            )
            self.assertEqual(
                [_comparable(result) for result in chunked["results"]],
                [_comparable(result) for result in single["results"]],
            )

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_failed_first_chunk_does_not_stop_later_chunks(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fixtures = [
                _subject_fixture(root / f"case-{index}")
                for index in range(4)
            ]
            fill_calls = 0

            def fake_process(command):
                nonlocal fill_calls
                if "fill-batch" in command:
                    fill_calls += 1
                    if fill_calls == 1:
                        return ProcessResult(1, "", "engine failed", command)
                    manifest = json.loads(
                        Path(command[-1]).read_text(encoding="utf-8")
                    )
                    return ProcessResult(
                        0,
                        json.dumps({"results": _write_plan_jobs(manifest)}),
                        "",
                        command,
                    )
                return real_run_process(command)

            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=(TEMPLATE_ID, LAYOUT),
            ), patch.object(
                batch_fill, "run_process", side_effect=fake_process
            ), patch.object(
                batch_fill, "_resolve_powershell", return_value="powershell"
            ):
                payload = fill_excel_batch(
                    fixtures,
                    verifier=VERIFIER,
                    excel_chunk_size=2,
                )

            self.assertFalse(payload["passed"])
            self.assertEqual(payload["excelBatchCalls"], 2)
            self.assertEqual(payload["verifyBatchCalls"], 1)
            self.assertEqual(payload["passedCount"], 2)
            self.assertEqual(payload["failedCount"], 2)
            for result in payload["results"][:2]:
                self.assertFalse(result["passed"])
                self.assertIn(
                    "excel_expense_engine_failed",
                    {item["type"] for item in result["failures"]},
                )
            for result in payload["results"][2:]:
                self.assertTrue(result["passed"], result["failures"])

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_verify_cache_dir_is_shared_for_repeated_templates(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            dup_a = _subject_fixture(root / "dup-a")
            dup_b = _subject_fixture(root / "dup-b")
            dup_b["template"] = dup_a["template"]
            explicit = _subject_fixture(root / "explicit")
            explicit["template"] = dup_a["template"]
            user_cache = root / "user-cache"
            user_cache.mkdir()
            explicit["cacheDir"] = str(user_cache)
            solo = _subject_fixture(root / "solo")
            verify_manifests: list[dict] = []
            cache_dirs_existed: list[bool] = []

            def fake_process(command):
                if "fill-batch" in command:
                    manifest = json.loads(
                        Path(command[-1]).read_text(encoding="utf-8")
                    )
                    return ProcessResult(
                        0,
                        json.dumps({"results": _write_plan_jobs(manifest)}),
                        "",
                        command,
                    )
                if "verify-batch" in command:
                    verify_manifest = json.loads(
                        Path(
                            command[command.index("--manifest") + 1]
                        ).read_text(encoding="utf-8")
                    )
                    verify_manifests.append(verify_manifest)
                    cache_dirs_existed.extend(
                        bool(job.get("cacheDir"))
                        and Path(job["cacheDir"]).is_dir()
                        for job in verify_manifest["jobs"]
                    )
                return real_run_process(command)

            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=(TEMPLATE_ID, LAYOUT),
            ), patch.object(
                batch_fill, "run_process", side_effect=fake_process
            ), patch.object(
                batch_fill, "_resolve_powershell", return_value="powershell"
            ):
                payload = fill_excel_batch(
                    [dup_a, dup_b, explicit, solo], verifier=VERIFIER
                )

            self.assertTrue(payload["passed"], payload["results"])
            self.assertEqual(payload["verifyBatchCalls"], 1)
            verify_jobs = verify_manifests[0]["jobs"]
            self.assertEqual(len(verify_jobs), 4)
            shared_cache = verify_jobs[0]["cacheDir"]
            self.assertTrue(shared_cache)
            self.assertEqual(Path(shared_cache).name, "verify-cache-1")
            self.assertEqual(verify_jobs[1]["cacheDir"], shared_cache)
            self.assertEqual(
                verify_jobs[2]["cacheDir"], str(user_cache.resolve())
            )
            self.assertIsNone(verify_jobs[3]["cacheDir"])
            self.assertEqual(
                cache_dirs_existed, [True, True, True, False]
            )


class ExcelChunkSizeValidationTests(unittest.TestCase):
    def test_invalid_chunk_sizes_fail_fast(self):
        with tempfile.TemporaryDirectory() as tmp:
            fixture = _subject_fixture(Path(tmp) / "case")
            for value in (0, -1, True, "2"):
                with self.subTest(value=value):
                    payload = fill_excel_batch(
                        [fixture], excel_chunk_size=value
                    )
                    self.assertFalse(payload["passed"])
                    self.assertEqual(payload["exitCode"], 2)
                    self.assertEqual(payload["total"], 0)
                    self.assertEqual(payload["baselineRecalcsSaved"], 0)
                    self.assertEqual(
                        {item["type"] for item in payload["failures"]},
                        {"excel_batch_chunk_size_invalid"},
                    )

    def test_manifest_args_forwards_explicit_chunk_size(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fixture = _subject_fixture(root / "case")
            manifest = root / "batch.json"
            manifest.write_text(
                json.dumps(
                    {
                        "jobs": [
                            {
                                key: str(value)
                                for key, value in fixture.items()
                            }
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            args = SimpleNamespace(
                manifest=str(manifest),
                dry_run=True,
                excel_chunk_size=0,
            )
            payload = fill_excel_batch_from_args(args)
            self.assertFalse(payload["passed"])
            self.assertEqual(payload["exitCode"], 2)
            self.assertEqual(
                {item["type"] for item in payload["failures"]},
                {"excel_batch_chunk_size_invalid"},
            )


class CellsBatchTests(unittest.TestCase):
    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_pure_cells_batch_uses_patch_batch_and_verify_batch(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fixed = _cells_fixture(root / "fixed", mode="fixed")
            rows = _cells_fixture(root / "rows", mode="rows")
            overflow = _cells_fixture(
                root / "overflow", mode="rows", overflow=True
            )
            rejected = _cells_fixture(
                root / "rejected", mode="fixed", placeholder=True
            )
            rejected["out"].write_bytes(b"old-date-delivery")
            old_sha = _sha256(rejected["out"])

            payload = fill_excel_batch(
                [fixed, rows, overflow, rejected],
                verifier=VERIFIER,
                overwrite=True,
            )

            self.assertFalse(payload["passed"])
            self.assertEqual(payload["exitCode"], 1)
            self.assertEqual(payload["total"], 4)
            self.assertEqual(payload["passedCount"], 2)
            self.assertEqual(payload["failedCount"], 2)
            self.assertEqual(payload["patchBatchCalls"], 1)
            self.assertEqual(payload["excelBatchCalls"], 0)
            self.assertEqual(payload["verifyBatchCalls"], 1)

            fixed_result, rows_result, overflow_result, rejected_result = (
                payload["results"]
            )
            for result in (fixed_result, rows_result):
                self.assertTrue(result["passed"], result["failures"])
                self.assertEqual(result["exitCode"], 0)

            for fixture, sheet_name, coordinate in (
                (fixed, "目标", "A1"),
                (rows, "明细", "B2"),
            ):
                out = fixture["out"]
                self.assertTrue(out.is_file())
                with zipfile.ZipFile(out) as archive:
                    sheet_xml = "".join(
                        archive.read(name).decode("utf-8")
                        for name in archive.namelist()
                        if name.startswith("xl/worksheets/sheet")
                        and name.endswith(".xml")
                    )
                self.assertIn("<v>45657</v>", sheet_xml)
                self.assertNotIn("inlineStr", sheet_xml)
                book = load_workbook(out, data_only=False)
                try:
                    cell = book[sheet_name][coordinate]
                    value = cell.value
                    self.assertEqual(cell.number_format, "yyyy-mm-dd")
                finally:
                    book.close()
                if isinstance(value, datetime):
                    value = value.date()
                self.assertEqual(value, date(2024, 12, 31))

            self.assertFalse(overflow_result["passed"])
            self.assertEqual(
                {item["type"] for item in overflow_result["failures"]},
                {"excel_row_overflow"},
            )
            self.assertFalse(overflow["out"].exists())

            self.assertFalse(rejected_result["passed"])
            self.assertEqual(rejected_result["exitCode"], 1)
            self.assertIn(
                "excel_verification_failed",
                {item["type"] for item in rejected_result["failures"]},
            )
            self.assertEqual(_sha256(rejected["out"]), old_sha)

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_cells_single_and_batch_results_match_field_by_field(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            good = _cells_fixture(root / "good", mode="fixed")
            bad = _cells_fixture(
                root / "bad", mode="rows", placeholder=True
            )
            good_single = fill_excel(
                template=good["template"],
                data=good["data"],
                profile=good["profile"],
                out=root / "single-good.xlsx",
                verifier=VERIFIER,
            )
            bad_single = fill_excel(
                template=bad["template"],
                data=bad["data"],
                profile=bad["profile"],
                out=root / "single-bad.xlsx",
                verifier=VERIFIER,
            )
            batch = fill_excel_batch(
                [
                    {**good, "out": root / "batch-good.xlsx"},
                    {**bad, "out": root / "batch-bad.xlsx"},
                ],
                verifier=VERIFIER,
            )
            self.assertEqual(batch["patchBatchCalls"], 1)
            self.assertEqual(batch["excelBatchCalls"], 0)
            self.assertEqual(batch["verifyBatchCalls"], 1)
            good_batch, bad_batch = batch["results"]

            self.assertTrue(good_single["passed"], good_single["failures"])
            self.assertTrue(good_batch["passed"], good_batch["failures"])
            self.assertFalse(bad_single["passed"])
            self.assertFalse(bad_batch["passed"])
            self.assertEqual(
                _cells_comparable(good_single),
                _cells_comparable(good_batch),
            )
            self.assertEqual(
                _cells_comparable(bad_single),
                _cells_comparable(bad_batch),
            )

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_mixed_cells_subject_batch_shares_manifests_and_detects_cross_type_collision(
        self,
    ):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            plain = _cells_fixture(root / "cells-plain", mode="fixed")
            recalc = _cells_fixture(
                root / "cells-recalc", mode="fixed", recalc=True
            )
            subject = _subject_fixture(root / "subject")
            collision_out = root / "cross-type-collision.xlsx"
            cells_collision = _cells_fixture(
                root / "cells-collision",
                mode="fixed",
                out=collision_out,
            )
            subject_collision = _subject_fixture(
                root / "subject-collision", out=collision_out
            )
            excel_manifests: list[dict] = []
            verify_manifests: list[dict] = []

            def fake_process(command):
                command = list(command)
                if "fill-batch" in command:
                    manifest = json.loads(
                        Path(command[-1]).read_text(encoding="utf-8")
                    )
                    excel_manifests.append(manifest)
                    return ProcessResult(
                        0,
                        json.dumps(
                            {"results": _write_plan_jobs(manifest)}
                        ),
                        "",
                        command,
                    )
                if "verify-batch" in command:
                    verify_manifests.append(
                        json.loads(
                            Path(
                                command[command.index("--manifest") + 1]
                            ).read_text(encoding="utf-8")
                        )
                    )
                return real_run_process(command)

            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=(TEMPLATE_ID, LAYOUT),
            ), patch.object(
                batch_fill, "run_process", side_effect=fake_process
            ), patch.object(
                batch_fill, "_resolve_powershell", return_value="powershell"
            ):
                payload = fill_excel_batch(
                    [
                        plain,
                        recalc,
                        subject,
                        cells_collision,
                        subject_collision,
                    ],
                    verifier=VERIFIER,
                )

            self.assertEqual(payload["total"], 5)
            self.assertEqual(payload["passedCount"], 3)
            self.assertEqual(payload["failedCount"], 2)
            self.assertEqual(payload["patchBatchCalls"], 1)
            self.assertEqual(payload["excelBatchCalls"], 1)
            self.assertEqual(payload["verifyBatchCalls"], 1)
            (
                plain_result,
                recalc_result,
                subject_result,
                collision_a,
                collision_b,
            ) = payload["results"]
            self.assertTrue(plain_result["passed"], plain_result["failures"])
            self.assertTrue(recalc_result["passed"], recalc_result["failures"])
            self.assertTrue(
                subject_result["passed"], subject_result["failures"]
            )
            for collision in (collision_a, collision_b):
                self.assertFalse(collision["passed"])
                self.assertEqual(
                    {
                        item["type"]
                        for item in collision["failures"]
                    },
                    {"excel_batch_duplicate_output"},
                )
            self.assertFalse(collision_out.exists())

            self.assertEqual(len(excel_manifests), 1)
            fill_jobs = excel_manifests[0]["jobs"]
            self.assertEqual(len(fill_jobs), 2)
            recalc_entries = [
                job for job in fill_jobs if job.get("sheets") == []
            ]
            subject_entries = [
                job for job in fill_jobs if job.get("sheets")
            ]
            self.assertEqual(len(recalc_entries), 1)
            self.assertEqual(len(subject_entries), 1)
            self.assertTrue(
                recalc_entries[0]["templatePath"].endswith("filled.xlsx")
            )
            self.assertTrue(
                recalc_entries[0]["outputPath"].endswith(
                    "recalculated.xlsx"
                )
            )
            self.assertEqual(recalc_entries[0]["recalculate"], "full")
            self.assertTrue(
                subject_entries[0]["templatePath"].endswith("registered.xlsx")
            )

            self.assertEqual(len(verify_manifests), 1)
            self.assertEqual(len(verify_manifests[0]["jobs"]), 3)
            recalc_warning_types = {
                item["type"] for item in recalc_result["warnings"]
            }
            self.assertNotIn(
                "excel_expense_recalc_ignored", recalc_warning_types
            )
            self.assertNotIn(
                "excel_expense_placeholders_skipped",
                recalc_warning_types,
            )

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_batch_cache_dir_falls_back_to_cells_and_subject_jobs(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            cells = _cells_fixture(root / "cells", mode="fixed")
            subject = _subject_fixture(root / "subject")
            cache_dir = root / "batch-cache"
            cache_dir.mkdir()
            verify_manifests: list[dict] = []

            def fake_process(command):
                command = list(command)
                if "fill-batch" in command:
                    manifest = json.loads(
                        Path(command[-1]).read_text(encoding="utf-8")
                    )
                    return ProcessResult(
                        0,
                        json.dumps(
                            {"results": _write_plan_jobs(manifest)}
                        ),
                        "",
                        command,
                    )
                if "verify-batch" in command:
                    verify_manifests.append(
                        json.loads(
                            Path(
                                command[command.index("--manifest") + 1]
                            ).read_text(encoding="utf-8")
                        )
                    )
                return real_run_process(command)

            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=(TEMPLATE_ID, LAYOUT),
            ), patch.object(
                batch_fill, "run_process", side_effect=fake_process
            ), patch.object(
                batch_fill, "_resolve_powershell", return_value="powershell"
            ):
                payload = fill_excel_batch(
                    [cells, subject],
                    verifier=VERIFIER,
                    cache_dir=str(cache_dir),
                )

            self.assertTrue(payload["passed"], payload["results"])
            self.assertEqual(payload["patchBatchCalls"], 1)
            self.assertEqual(payload["excelBatchCalls"], 1)
            self.assertEqual(payload["verifyBatchCalls"], 1)
            self.assertEqual(len(verify_manifests), 1)
            jobs = verify_manifests[0]["jobs"]
            self.assertEqual(len(jobs), 2)
            expected = str(cache_dir.resolve())
            for job in jobs:
                self.assertEqual(job["cacheDir"], expected)


class BatchCliAndDryRunTests(unittest.TestCase):
    def test_manifest_relative_paths_and_compact_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fixture = _subject_fixture(root / "case")
            manifest_dir = root / "manifests"
            manifest_dir.mkdir()
            relative = {
                "template": "../case/template.xlsx",
                "data": "../case/data.xlsx",
                "profile": "../case/profile.json",
                "out": "../case/out.xlsx",
            }
            manifest = manifest_dir / "batch.json"
            manifest.write_text(
                json.dumps({"jobs": [relative]}, ensure_ascii=False),
                encoding="utf-8",
            )
            stdout = io.StringIO()
            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=(TEMPLATE_ID, LAYOUT),
            ), redirect_stdout(stdout):
                code = cli_main(
                    [
                        "fill-batch",
                        "--manifest",
                        str(manifest),
                        "--dry-run",
                        "--compact",
                    ]
                )
            self.assertEqual(code, 0)
            text = stdout.getvalue()
            self.assertEqual(text.count("\n"), 1)
            payload = json.loads(text)
            self.assertEqual(payload["command"], "fill-batch")
            self.assertTrue(payload["passed"])
            self.assertEqual(payload["excelBatchCalls"], 0)
            self.assertEqual(payload["verifyBatchCalls"], 0)
            self.assertEqual(payload["total"], 1)
            result = payload["results"][0]
            self.assertTrue(result["dryRun"])
            self.assertEqual(result["template"], str(fixture["template"].resolve()))
            self.assertEqual(result["data"], str(fixture["data"].resolve()))
            self.assertEqual(result["profile"], str(fixture["profile"].resolve()))
            self.assertEqual(result["out"], str(fixture["out"].resolve()))
            self.assertNotIn("steps", result["assessment"])
            self.assertFalse(fixture["out"].exists())

    def test_all_relative_path_fields_resolve_from_manifest_directory(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp) / "manifest-dir"
            item = {
                "template": "t.xlsx",
                "data": "d.xlsx",
                "out": "o.xlsx",
                "profile": "p.json",
                "priorData": "prior.xlsx",
                "prior_data": "prior2.xlsx",
                "tieout": "tie.json",
                "cacheDir": "cache",
                "cache_dir": "cache2",
                "verifier": "verifier",
                "expenseHome": "home",
                "expense_home": "home2",
            }
            resolved = _resolve_manifest_item_paths(item, base)
            for key in (
                "template",
                "data",
                "out",
                "profile",
                "priorData",
                "prior_data",
                "tieout",
                "cacheDir",
                "cache_dir",
                "verifier",
                "expenseHome",
                "expense_home",
            ):
                self.assertTrue(Path(resolved[key]).is_absolute(), key)
                self.assertEqual(Path(resolved[key]).parent, base.resolve())

    def test_empty_and_corrupt_manifests_exit_two(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            cases = [
                ({"jobs": []}, "excel_batch_empty"),
                ("{broken", "excel_batch_manifest_invalid"),
                ({"jobs": {}}, "excel_batch_manifest_invalid"),
            ]
            for number, (content, failure_type) in enumerate(cases):
                with self.subTest(failure_type=failure_type, number=number):
                    manifest = root / f"manifest-{number}.json"
                    if isinstance(content, str):
                        manifest.write_text(content, encoding="utf-8")
                    else:
                        manifest.write_text(
                            json.dumps(content), encoding="utf-8"
                        )
                    stdout = io.StringIO()
                    with redirect_stdout(stdout):
                        code = cli_main(
                            [
                                "fill-batch",
                                "--manifest",
                                str(manifest),
                                "--compact",
                            ]
                        )
                    self.assertEqual(code, 2)
                    payload = json.loads(stdout.getvalue())
                    self.assertEqual(payload["command"], "fill-batch")
                    self.assertFalse(payload["passed"])
                    self.assertEqual(payload["exitCode"], 2)
                    self.assertEqual(payload["total"], 0)
                    self.assertEqual(
                        {item["type"] for item in payload["failures"]},
                        {failure_type},
                    )


class ManifestFlagTests(unittest.TestCase):
    def test_flags_require_actual_booleans_before_planning(self):
        job = dict(template="test.xlsx", data="tb.xlsx", out="delivery.xlsx", profile="test.json")
        for field in ("overwrite", "verify", "dryRun", "require_tie", "allowPlaceholders",
                      "recalc", "allowExpenseWarnings"):
            with self.subTest(field=field), patch.object(batch_fill, "_profile_is_cells") as plan:
                payload = fill_excel_batch([{**job, field: "false"}])
                plan.assert_not_called()
                failure = payload["results"][0]["failures"][0]
                self.assertEqual(failure["type"], "excel_batch_job_invalid")
                self.assertIn(field, failure["message"])

    def test_daemon_flag_rejects_string_false(self):
        with tempfile.TemporaryDirectory() as tmp:
            manifest = Path(tmp) / "jobs.json"
            manifest.write_text('{"excelDaemon":"false","jobs":[{}]}', encoding="utf8")
            with patch.object(batch_fill, "fill_excel_batch") as run:
                result = fill_excel_batch_from_args(SimpleNamespace(manifest=manifest))
                run.assert_not_called()
                self.assertEqual(result["exitCode"], 2)


class VerifyOutputValidationTests(unittest.TestCase):
    def _run_report_case(
        self, fixtures, reports_for_jobs, *, verify_returncode=None
    ):
        def fake_process(command):
            command = list(command)
            if "fill-batch" in command:
                manifest = json.loads(
                    Path(command[-1]).read_text(encoding="utf-8")
                )
                return ProcessResult(
                    0,
                    json.dumps({"results": _write_plan_jobs(manifest)}),
                    "",
                    command,
                )
            manifest = json.loads(
                Path(command[command.index("--manifest") + 1]).read_text(
                    encoding="utf-8"
                )
            )
            reports = reports_for_jobs(manifest["jobs"])
            passed_count = sum(
                1 for report in reports if report.get("passed") is True
            )
            payload = {
                "passed": passed_count == len(reports),
                "command": "verify-batch",
                "total": len(reports),
                "passedCount": passed_count,
                "failedCount": len(reports) - passed_count,
                "elapsedMs": 0,
                "results": reports,
            }
            returncode = (
                verify_returncode
                if verify_returncode is not None
                else (0 if payload["passed"] else 1)
            )
            return ProcessResult(
                returncode, json.dumps(payload), "", command
            )

        with patch(
            "workpaper_quickfill.subjects.identify",
            return_value=(TEMPLATE_ID, LAYOUT),
        ), patch.object(
            batch_fill, "run_process", side_effect=fake_process
        ), patch.object(
            batch_fill, "_resolve_powershell", return_value="powershell"
        ):
            return fill_excel_batch(fixtures, verifier=VERIFIER)

    def _assert_rejected_without_delivery(self, result, out_path):
        self.assertFalse(result["passed"], result.get("failures"))
        self.assertIn(
            "excel_expense_verify_output_invalid",
            {failure["type"] for failure in result["failures"]},
        )
        self.assertFalse(out_path.exists())

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_missing_per_job_exit_code_fails_only_that_job(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            missing = _subject_fixture(root / "missing")
            good = _subject_fixture(root / "good")

            def missing_code(jobs):
                reports = [_verify_job_report(job) for job in jobs]
                reports[0].pop("exitCode")
                return reports

            payload = self._run_report_case([missing, good], missing_code)

            self.assertFalse(payload["passed"])
            self.assertEqual(payload["exitCode"], 1)
            self.assertEqual(payload["excelBatchCalls"], 1)
            self.assertEqual(payload["verifyBatchCalls"], 1)
            failed, passed = payload["results"]
            self.assertFalse(failed["passed"])
            self.assertEqual(
                {item["type"] for item in failed["failures"]},
                {"excel_expense_verify_output_invalid"},
            )
            self.assertEqual(failed["verification"]["exitCode"], 2)
            self.assertTrue(failed["verification"]["parseError"])
            self.assertTrue(passed["passed"], passed["failures"])
            self.assertEqual(passed["exitCode"], 0)

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_out_of_order_reports_reject_only_mismatched_jobs(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            first = _subject_fixture(root / "first")
            second = _subject_fixture(root / "second")
            third = _subject_fixture(root / "third")

            def build_reports(jobs):
                return [
                    _verify_job_report(jobs[1]),
                    _verify_job_report(jobs[0]),
                    _verify_job_report(jobs[2]),
                ]

            payload = self._run_report_case(
                [first, second, third], build_reports
            )

            self.assertFalse(payload["passed"])
            self.assertEqual(payload["verifyBatchCalls"], 1)
            self.assertEqual(payload["passedCount"], 1)
            self.assertEqual(payload["failedCount"], 2)
            self._assert_rejected_without_delivery(
                payload["results"][0], first["out"]
            )
            self._assert_rejected_without_delivery(
                payload["results"][1], second["out"]
            )
            self.assertTrue(
                payload["results"][2]["passed"],
                payload["results"][2]["failures"],
            )
            self.assertTrue(third["out"].is_file())

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_template_identity_mismatch_rejects_only_that_job(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            mismatched = _subject_fixture(root / "mismatched")
            good = _subject_fixture(root / "good")
            wrong_template = str(
                (root / "not-this-template.xlsx").resolve()
            )

            def build_reports(jobs):
                return [
                    _verify_job_report(
                        jobs[0], template=wrong_template
                    ),
                    _verify_job_report(jobs[1]),
                ]

            payload = self._run_report_case(
                [mismatched, good], build_reports
            )

            self.assertFalse(payload["passed"])
            self._assert_rejected_without_delivery(
                payload["results"][0], mismatched["out"]
            )
            self.assertTrue(
                payload["results"][1]["passed"],
                payload["results"][1]["failures"],
            )
            self.assertTrue(good["out"].is_file())

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_missing_delivered_identity_rejects_only_that_job(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            missing = _subject_fixture(root / "missing")
            good = _subject_fixture(root / "good")

            def build_reports(jobs):
                report = _verify_job_report(jobs[0])
                report.pop("delivered")
                return [report, _verify_job_report(jobs[1])]

            payload = self._run_report_case([missing, good], build_reports)

            self.assertFalse(payload["passed"])
            self._assert_rejected_without_delivery(
                payload["results"][0], missing["out"]
            )
            self.assertTrue(
                payload["results"][1]["passed"],
                payload["results"][1]["failures"],
            )
            self.assertTrue(good["out"].is_file())

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_process_exit_two_rejects_whole_group_despite_passing_report(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            first = _subject_fixture(root / "first")
            second = _subject_fixture(root / "second")

            def build_reports(jobs):
                return [_verify_job_report(job) for job in jobs]

            payload = self._run_report_case(
                [first, second], build_reports, verify_returncode=2
            )

            self.assertFalse(payload["passed"])
            self.assertEqual(payload["verifyBatchCalls"], 1)
            self.assertEqual(payload["passedCount"], 0)
            self.assertEqual(payload["failedCount"], 2)
            self._assert_rejected_without_delivery(
                payload["results"][0], first["out"]
            )
            self._assert_rejected_without_delivery(
                payload["results"][1], second["out"]
            )

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_inconsistent_exit_code_and_passed_rejects_only_that_job(self):
        cases = (
            ("exit-zero-passed-false", {"exitCode": 0, "passed": False}),
            ("exit-one-passed-true", {"exitCode": 1, "passed": True}),
            ("non-boolean-passed", {"exitCode": 0, "passed": "true"}),
        )
        for name, overrides in cases:
            with self.subTest(case=name), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                bad = _subject_fixture(root / "bad")
                good = _subject_fixture(root / "good")

                def build_reports(jobs, overrides=overrides):
                    return [
                        _verify_job_report(jobs[0], **overrides),
                        _verify_job_report(jobs[1]),
                    ]

                payload = self._run_report_case(
                    [bad, good], build_reports
                )

                self.assertFalse(payload["passed"])
                self._assert_rejected_without_delivery(
                    payload["results"][0], bad["out"]
                )
                self.assertTrue(
                    payload["results"][1]["passed"],
                    payload["results"][1]["failures"],
                )
                self.assertTrue(good["out"].is_file())


class DeliveryBatchModeTests(unittest.TestCase):
    def test_batch_mode_matches_serial_artifacts_and_calls_fill_once(self):
        from scripts import run_delivery_batch as delivery

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            all_catalog = delivery.catalog()
            catalog = {
                key: layout
                for key, layout in all_catalog.items()
                if layout["code"] in ("FK", "I")
            }
            key_by_name = {
                layout["name"]: key for key, layout in catalog.items()
            }
            templates = root / "templates"
            for layout in catalog.values():
                path = (
                    templates
                    / (
                        "J 其他项目"
                        if layout["code"].startswith("J")
                        else "E-K 实质性底稿"
                    )
                    / layout["name"]
                )
                path.parent.mkdir(parents=True, exist_ok=True)
                Workbook().save(path)
            coverage = {
                Path(layout["name"]).stem: {"formulas": 1}
                for layout in catalog.values()
            }
            batch_calls: list[list[dict]] = []
            serial_calls = 0

            def write_output(code, template, out, toc):
                book = load_workbook(template)
                _, entry, expected, totals = delivery.fixture(
                    code, toc=toc or None
                )
                target = {**expected, **totals}
                if code == "FK":
                    target["I6"] = 1237
                target.update(
                    (delivery.R3_SUBJECTS.get(code) or {}).get("readback")
                    or {}
                )
                for address, value in target.items():
                    if "!" in address:
                        sheet_name, coordinate = address.rsplit("!", 1)
                    else:
                        sheet_name, coordinate = entry["sheet"], address
                    if sheet_name not in book.sheetnames:
                        book.create_sheet(sheet_name)
                    book[sheet_name][coordinate] = value
                book.save(out)
                return expected, totals

            def payload_for(code, template, out, toc):
                expected, totals = write_output(code, template, out, toc)
                # The writer already saved the values; derive the same count
                # from the fixture (write_output saved before returning).
                return {
                    "passed": True,
                    "exitCode": 0,
                    "fill": {
                        "attempted": True,
                        "succeeded": True,
                        "plannedCells": len(expected),
                        "writtenCells": len(expected),
                        "verifiedCells": len(expected),
                        "verifiedTotals": len(totals),
                        "engineReportedErrorCount": 0,
                    },
                    "verification": {
                        "checks": {
                            "formulaPreservation": {
                                "checked": True,
                                "passed": True,
                                "templateFormulaCount": coverage[
                                    Path(
                                        catalog[
                                            next(
                                                k
                                                for k, v in catalog.items()
                                                if v["code"] == code
                                            )
                                        ]["name"]
                                    ).stem
                                ]["formulas"],
                            },
                            "sumRanges": {"checked": True, "passed": True},
                            "excelErrors": {"checked": True, "passed": True},
                            "placeholders": {
                                "checked": True,
                                "passed": True,
                                "hitCount": 0,
                            },
                        }
                    },
                    "verificationEffective": {
                        "passed": True,
                        "exitCodeConsistent": True,
                        "unchangedPlaceholderCount": 0,
                        "acceptedExistingErrors": [],
                        "formulaModifiedWarningCount": 0,
                    },
                    "failures": [],
                }

            def fake_batch(jobs, **kwargs):
                batch_calls.append(list(jobs))
                results = []
                for job in jobs:
                    profile = json.loads(
                        Path(job["profile"]).read_text(encoding="utf-8")
                    )
                    results.append(
                        payload_for(
                            profile["subject"],
                            Path(job["template"]),
                            Path(job["out"]),
                            profile.get("toc") or {},
                        )
                    )
                return {
                    "command": "fill-batch",
                    "passed": True,
                    "exitCode": 0,
                    "total": len(results),
                    "passedCount": len(results),
                    "failedCount": 0,
                    "results": results,
                }

            def fake_fill(*, template, data, profile, out, **kwargs):
                nonlocal serial_calls
                serial_calls += 1
                profile_data = json.loads(
                    Path(profile).read_text(encoding="utf-8")
                )
                return payload_for(
                    profile_data["subject"],
                    Path(template),
                    Path(out),
                    profile_data.get("toc") or {},
                )

            patches = (
                patch.object(delivery, "catalog", return_value=catalog),
                patch.object(delivery, "TEMPLATES", templates),
                patch.object(
                    delivery,
                    "digest",
                    side_effect=lambda path: key_by_name[Path(path).name],
                ),
                patch.object(
                    delivery, "read_coverage", return_value=coverage
                ),
                patch.object(
                    delivery, "fill_excel_batch", side_effect=fake_batch
                ),
                patch.object(
                    delivery, "fill_expense", side_effect=fake_fill
                ),
            )
            batch_out = root / "batch-out"
            serial_out = root / "serial-out"
            try:
                with patches[0], patches[1], patches[2], patches[3], patches[4], patches[5], redirect_stdout(io.StringIO()):
                    delivery.main(
                        [
                            "--out",
                            str(batch_out),
                            "--codes",
                            "FK",
                            "I",
                            "--batch",
                        ]
                    )
                    self.assertEqual(len(batch_calls), 1)
                    self.assertEqual(len(batch_calls[0]), 2)
                    self.assertEqual(serial_calls, 0)
                    delivery.main(
                        [
                            "--out",
                            str(serial_out),
                            "--codes",
                            "FK",
                            "I",
                        ]
                    )
                    self.assertEqual(serial_calls, 2)
                    self.assertEqual(len(batch_calls), 1)
            finally:
                for item in patches:
                    item.stop()

            self.assertEqual(
                sorted(path.name for path in batch_out.iterdir()),
                sorted(path.name for path in serial_out.iterdir()),
            )
            self.assertEqual(
                sorted(path.name for path in batch_out.iterdir()),
                ["FK.json", "I.json", "delivery-selection.json"],
            )
            for path in batch_out.iterdir():
                self.assertEqual(
                    json.loads(path.read_text(encoding="utf-8")),
                    json.loads(
                        (serial_out / path.name).read_text(encoding="utf-8")
                    ),
                    path.name,
                )


class LazyBatchImportTests(unittest.TestCase):
    def test_subjects_compact_does_not_import_openpyxl_or_batch_fill(self):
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
print(json.dumps({
    "code": code,
    "openpyxl": "openpyxl" in sys.modules,
    "batch_fill": "workpaper_quickfill.batch_fill" in sys.modules,
    "payload": json.loads(buffer.getvalue())["command"],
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
        self.assertFalse(summary["openpyxl"])
        self.assertFalse(summary["batch_fill"])
        self.assertEqual(summary["payload"], "subjects")


if __name__ == "__main__":
    unittest.main()
