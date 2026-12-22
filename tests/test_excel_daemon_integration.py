"""Opt-in Excel COM daemon integration without a real desktop Excel session."""

from __future__ import annotations

import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from workpaper_quickfill import batch_fill, excel_common, excel_daemon, expense_fill, excel_fill
from workpaper_quickfill.cli import build_parser, main as cli_main
from workpaper_quickfill.excel_fill import _init_cells_result
from workpaper_quickfill.expense_fill import _init_expense_result
from workpaper_quickfill.runner import ProcessResult


ROOT = Path(__file__).resolve().parents[1]


def _process(returncode: int, payload: dict, command: list[str]) -> ProcessResult:
    return ProcessResult(
        returncode,
        json.dumps(payload, ensure_ascii=False),
        "",
        [str(item) for item in command],
    )


def _verifier_tools(root: Path, *, with_client: bool = True) -> tuple[Path, Path]:
    tools = root / "verifier"
    tools.mkdir(parents=True)
    batch = tools / "excel_batch.ps1"
    batch.write_text("# synthetic one-shot batch", encoding="utf-8")
    (tools / "audit_verify.py").write_text("# synthetic verifier", encoding="utf-8")
    (tools / "xlsx_fast.py").write_text("# synthetic patch engine", encoding="utf-8")
    if with_client:
        (tools / "excel_daemon_client.py").write_text(
            "# synthetic daemon client", encoding="utf-8"
        )
    return tools, batch


def _expense_plan() -> dict:
    return {
        "subjectCode": "6602",
        "cellCount": 1,
        "jobs": [
            {
                "sheet": "明细表",
                "plan": [
                    {"row": 0, "cells": [{"col": 0, "value": "x"}]}
                ],
            }
        ],
        "totals": [],
    }


def _expense_preparer(batch_path: Path):
    def prepare(result, **kwargs):
        root = Path(kwargs["temp_root"])
        temp_out = root / "filled.xlsx"
        temp_out.write_bytes(b"synthetic workbook")
        template = Path(kwargs["template_path"])
        template.parent.mkdir(parents=True, exist_ok=True)
        template.write_bytes(b"synthetic template")
        result["fill"]["plannedCells"] = 1
        return {
            "result": result,
            "finished": False,
            "temp_root": root,
            "temp_out": temp_out,
            "baseline_path": root / "baseline.xlsx",
            "template_path": template,
            "data_path": Path(kwargs["data_path"]),
            "out_path": Path(kwargs["out_path"]),
            "profile_path": Path(kwargs["profile_path"]),
            "accepted_existing_errors": [],
            "compare_placeholders": set(),
            "effective_verify": None,
            "audit_path": root / "audit_verify.py",
            "batch_path": batch_path,
            "powershell": "powershell",
            "subject_code": "6602",
            "verify": False,
            "require_tie": False,
            "started": kwargs["started"],
            "overwrite": False,
            "plan_obj": _expense_plan(),
        }

    return prepare


class DaemonFlagTests(unittest.TestCase):
    def test_is_daemon_enabled_flag_and_environment(self) -> None:
        with patch.dict(os.environ, {"WORKPAPER_EXCEL_DAEMON": ""}, clear=False):
            self.assertFalse(excel_daemon.is_daemon_enabled())
            self.assertFalse(excel_daemon.is_daemon_enabled(False))
            self.assertTrue(excel_daemon.is_daemon_enabled(True))
        for value in ("1", "true", "TRUE", "yes", "on", " on "):
            with self.subTest(value=value), patch.dict(
                os.environ, {"WORKPAPER_EXCEL_DAEMON": value}, clear=False
            ):
                self.assertTrue(excel_daemon.is_daemon_enabled(False))
        for value in ("", "0", "false", "off"):
            with self.subTest(value=value), patch.dict(
                os.environ, {"WORKPAPER_EXCEL_DAEMON": value}, clear=False
            ):
                self.assertFalse(excel_daemon.is_daemon_enabled(False))

    def test_cli_parses_excel_daemon_flags(self) -> None:
        base = [
            "fill",
            "--template", "template.xlsx",
            "--data", "data.xlsx",
            "--profile", "profile.json",
            "--out", "out.xlsx",
        ]
        fill_args = build_parser().parse_args(base + ["--excel-daemon"])
        self.assertTrue(fill_args.excel_daemon)
        batch_args = build_parser().parse_args(
            ["fill-batch", "--manifest", "jobs.json", "--excel-daemon"]
        )
        self.assertTrue(batch_args.excel_daemon)
        daemon_args = build_parser().parse_args(
            [
                "excel-daemon", "start",
                "--idle-timeout", "30",
                "--pipe-name", "quickfill-test",
                "--compact",
            ]
        )
        self.assertEqual(daemon_args.action, "start")
        self.assertEqual(daemon_args.idle_timeout, 30)
        self.assertEqual(daemon_args.pipe_name, "quickfill-test")
        self.assertTrue(daemon_args.compact)

    def test_subjects_compact_does_not_import_excel_daemon(self) -> None:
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
        "workpaper_quickfill.excel_daemon",
    ) if name in sys.modules
]
print(json.dumps({"code": code, "heavy": heavy, "payload": json.loads(buffer.getvalue())}))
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


class DaemonManagementTests(unittest.TestCase):
    @unittest.skipUnless(os.name == "nt", "需要 Windows 才能管理 Excel COM 守护进程")
    def test_cli_dispatches_all_daemon_actions(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tools, _batch = _verifier_tools(Path(tmp))
            commands: list[list[str]] = []

            def fake_run(command):
                commands.append([str(item) for item in command])
                action = str(command[3])
                return _process(
                    0,
                    {
                        "ok": True,
                        "running": action == "status",
                        "daemonPid": 4242,
                        "action": action,
                    },
                    list(command),
                )

            with patch.object(
                excel_common,
                "_discover_tools",
                return_value=(tools / "xlsx_fast.py", tools / "audit_verify.py"),
            ), patch.object(excel_daemon, "run_process", side_effect=fake_run):
                for action in ("start", "status", "ping", "stop"):
                    argv = [
                        "excel-daemon", action,
                        "--pipe-name", "quickfill-test",
                        "--compact",
                    ]
                    if action == "start":
                        argv.extend(["--idle-timeout", "30"])
                    buffer = io.StringIO()
                    with redirect_stdout(buffer):
                        code = cli_main(argv)
                    self.assertEqual(code, 0, buffer.getvalue())
                    payload = json.loads(buffer.getvalue())
                    self.assertEqual(payload["command"], "excel-daemon")
                    self.assertEqual(payload["action"], action)
                    self.assertTrue(payload["passed"])
                    self.assertEqual(payload["exitCode"], 0)

            self.assertEqual(len(commands), 4)
            for action, command in zip(
                ("start", "status", "ping", "stop"), commands
            ):
                self.assertEqual(command[:5], [
                    sys.executable,
                    "-B",
                    str(tools / "excel_daemon_client.py"),
                    action,
                    "--idle-timeout" if action == "start" else "--pipe-name",
                ])
                self.assertIn("--pipe-name", command)
                self.assertIn("quickfill-test", command)
                self.assertEqual("--idle-timeout" in command, action == "start")

    @unittest.skipUnless(os.name == "nt", "需要 Windows 才能管理 Excel COM 守护进程")
    def test_missing_client_returns_structured_exit_code_two(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tools, _batch = _verifier_tools(Path(tmp), with_client=False)
            with patch.object(
                excel_common,
                "_discover_tools",
                return_value=(tools / "xlsx_fast.py", tools / "audit_verify.py"),
            ):
                payload = excel_daemon.manage_excel_daemon(action="status")
            self.assertEqual(payload["command"], "excel-daemon")
            self.assertEqual(payload["action"], "status")
            self.assertFalse(payload["ok"])
            self.assertFalse(payload["passed"])
            self.assertEqual(payload["exitCode"], 2)
            self.assertEqual(payload["failure"]["type"], "excel_daemon_unavailable")


class ExpenseDaemonTests(unittest.TestCase):
    def _run_expense(
        self,
        *,
        returncode: int,
        error_count: int,
        client_present: bool = True,
        daemon_exit_two: bool = False,
    ) -> tuple[dict, list[list[str]], list[str]]:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            tools, batch = _verifier_tools(root, with_client=client_present)
            client = tools / "excel_daemon_client.py"
            calls: list[list[str]] = []

            def fake_run(command):
                calls.append([str(item) for item in command])
                if daemon_exit_two and str(client) in calls[-1]:
                    return _process(2, {"ok": False, "error": "daemon down"}, calls[-1])
                return _process(
                    returncode,
                    {
                        "ok": True,
                        "results": [
                            {
                                "ok": True,
                                "writtenCells": 1,
                                "errorCount": error_count,
                                "formulaCount": 0,
                                "elapsedMs": 1,
                            }
                        ],
                    },
                    calls[-1],
                )

            with patch.object(
                expense_fill,
                "_prepare_expense_job",
                side_effect=_expense_preparer(batch),
            ), patch.object(
                expense_fill, "_install_checked_workbook"
            ), patch.object(
                expense_fill, "run_process", side_effect=fake_run
            ):
                result = expense_fill.fill_expense(
                    template=root / "template.xlsx",
                    data=root / "data.xlsx",
                    out=root / "out.xlsx",
                    profile=root / "profile.json",
                    verify=False,
                    excel_daemon=True,
                )
            return result, calls, [str(client), str(batch)]

    def test_daemon_exit_zero_and_one_are_never_retried(self) -> None:
        for returncode, error_count, passed in (
            (0, 0, True),
            (1, 1, False),
        ):
            with self.subTest(returncode=returncode):
                result, calls, (_client, _batch) = self._run_expense(
                    returncode=returncode,
                    error_count=error_count,
                )
                self.assertEqual(len(calls), 1)
                self.assertEqual(result["fill"]["engineMode"], "daemon")
                self.assertEqual(result["passed"], passed)
                self.assertEqual(result["exitCode"], returncode)
                self.assertNotIn(
                    "excel_daemon_fallback",
                    [item.get("type") for item in result["warnings"]],
                )

    def test_daemon_exit_two_falls_back_and_records_warning(self) -> None:
        result, calls, (client, batch) = self._run_expense(
            returncode=0,
            error_count=0,
            daemon_exit_two=True,
        )
        self.assertEqual(len(calls), 2)
        self.assertIn(client, calls[0])
        self.assertIn(batch, calls[1])
        self.assertTrue(result["passed"])
        self.assertEqual(result["exitCode"], 0)
        self.assertNotIn("engineMode", result["fill"])
        warnings = [
            item for item in result["warnings"]
            if item.get("type") == "excel_daemon_fallback"
        ]
        self.assertEqual(len(warnings), 1)
        self.assertIn("退出码 2", warnings[0]["message"])

    def test_missing_client_falls_back_without_calling_daemon(self) -> None:
        result, calls, (_client, batch) = self._run_expense(
            returncode=0,
            error_count=0,
            client_present=False,
        )
        self.assertEqual(len(calls), 1)
        self.assertIn(batch, calls[0])
        self.assertTrue(result["passed"])
        warnings = [
            item for item in result["warnings"]
            if item.get("type") == "excel_daemon_fallback"
        ]
        self.assertEqual(len(warnings), 1)
        self.assertEqual(
            warnings[0]["message"],
            "未找到 excel_daemon_client.py，已自动回退到一次性 excel_batch.ps1。",
        )


class BatchDaemonTests(unittest.TestCase):
    def _run_batch(
        self,
        *,
        daemon_exit_two: bool,
    ) -> tuple[dict, list[list[str]], list[str]]:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            tools, batch = _verifier_tools(root)
            client = tools / "excel_daemon_client.py"
            template = root / "template.xlsx"
            data = root / "data.xlsx"
            profile = root / "profile.json"
            out = root / "out.xlsx"
            template.write_bytes(b"synthetic template")
            data.write_bytes(b"synthetic data")
            profile.write_text('{"kind": "expense"}', encoding="utf-8")
            job = {
                "template": str(template),
                "data": str(data),
                "out": str(out),
                "profile": str(profile),
            }
            calls: list[list[str]] = []

            def fake_run(command):
                calls.append([str(item) for item in command])
                if daemon_exit_two and str(client) in calls[-1]:
                    return _process(2, {"ok": False}, calls[-1])
                return _process(
                    0,
                    {
                        "ok": True,
                        "results": [
                            {
                                "ok": True,
                                "writtenCells": 1,
                                "errorCount": 0,
                                "formulaCount": 0,
                                "elapsedMs": 1,
                            }
                        ],
                    },
                    calls[-1],
                )

            with patch.object(
                batch_fill,
                "_prepare_expense_job",
                side_effect=_expense_preparer(batch),
            ), patch.object(
                expense_fill, "_install_checked_workbook"
            ), patch.object(
                batch_fill, "run_process", side_effect=fake_run
            ):
                result = batch_fill.fill_excel_batch(
                    [job],
                    verify=False,
                    excel_daemon=True,
                )
            return result, calls, [str(client), str(batch)]

    def test_success_uses_daemon_once(self) -> None:
        result, calls, (client, _batch) = self._run_batch(
            daemon_exit_two=False
        )
        self.assertEqual(len(calls), 1)
        self.assertIn(client, calls[0])
        self.assertTrue(result["passed"])
        self.assertEqual(result["exitCode"], 0)
        item = result["results"][0]
        self.assertEqual(item["fill"]["engineMode"], "daemon")
        self.assertNotIn(
            "excel_daemon_fallback",
            [warning.get("type") for warning in item["warnings"]],
        )

    def test_exit_two_falls_back_and_warns_each_job(self) -> None:
        result, calls, (client, batch) = self._run_batch(
            daemon_exit_two=True
        )
        self.assertEqual(len(calls), 2)
        self.assertIn(client, calls[0])
        self.assertIn(batch, calls[1])
        self.assertTrue(result["passed"])
        item = result["results"][0]
        self.assertNotIn("engineMode", item["fill"])
        self.assertIn(
            "excel_daemon_fallback",
            [warning.get("type") for warning in item["warnings"]],
        )

    def test_manifest_top_level_flag_and_cli_flag_are_forwarded(self) -> None:
        for manifest_payload, cli_flag, expected in (
            ({"excelDaemon": True, "jobs": []}, False, True),
            ({"excel_daemon": True, "jobs": []}, False, True),
            ({"jobs": []}, True, True),
            ({"jobs": []}, False, False),
        ):
            with self.subTest(
                manifest_payload=manifest_payload, cli_flag=cli_flag
            ), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                manifest = root / "jobs.json"
                manifest.write_text(
                    json.dumps(manifest_payload, ensure_ascii=False),
                    encoding="utf-8",
                )
                args = SimpleNamespace(
                    manifest=str(manifest),
                    dry_run=False,
                    overwrite=False,
                    no_verify=False,
                    require_tie=False,
                    verifier=None,
                    expense_home=None,
                    node=None,
                    allow_expense_warnings=False,
                    cache_dir=None,
                    excel_chunk_size=None,
                    excel_daemon=cli_flag,
                )
                with patch.object(
                    batch_fill,
                    "fill_excel_batch",
                    return_value={"passed": True, "exitCode": 0},
                ) as invoked:
                    batch_fill.fill_excel_batch_from_args(args)
                self.assertEqual(
                    invoked.call_args.kwargs["excel_daemon"], expected
                )


class ExcelRecalcDaemonTests(unittest.TestCase):
    def _run_recalc(self, *, excel_daemon_flag: bool) -> tuple[dict, list]:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            captured_envs: list = []

            def prepare(result, **kwargs):
                temp_root = Path(kwargs["temp_root"])
                temp_out = temp_root / "filled.xlsx"
                temp_out.write_bytes(b"synthetic workbook")
                result["fill"]["plannedCells"] = 1
                return {
                    "result": result,
                    "finished": False,
                    "plan": {
                        "ops": [],
                        "cellCount": 1,
                        "sheetCounts": {},
                        "expected": {},
                    },
                    "template_path": Path(kwargs["template_path"]),
                    "data_path": Path(kwargs["data_path"]),
                    "out_path": Path(kwargs["out_path"]),
                    "profile_path": Path(kwargs["profile_path"]),
                    "temp_root": temp_root,
                    "temp_out": temp_out,
                    "effective_verify": {
                        "staleYears": [],
                        "cutoff": None,
                        "tieout": None,
                        "cacheDir": None,
                        "allowPlaceholders": False,
                        "recalc": True,
                    },
                    "xlsx_fast": temp_root / "xlsx_fast.py",
                    "audit_verify": temp_root / "audit_verify.py",
                    "audit_path": temp_root / "audit_verify.py",
                    "verify": True,
                    "require_tie": False,
                    "started": kwargs["started"],
                    "overwrite": False,
                }

            verification = {
                "passed": True,
                "exitCode": 0,
                "checks": {
                    name: {"checked": True, "passed": True}
                    for name in (
                        "formulaPreservation",
                        "excelErrors",
                        "sumRanges",
                        "placeholders",
                    )
                },
                "failures": [],
                "warnings": [],
            }

            def fake_run(command, **kwargs):
                text = " ".join(str(item) for item in command)
                if "audit_verify.py" in text:
                    captured_envs.append(kwargs.get("env"))
                    return _process(0, verification, list(command))
                return _process(
                    0,
                    {"ok": True, "writtenCells": 1},
                    list(command),
                )

            with patch.object(
                excel_fill, "_prepare_cells_job", side_effect=prepare
            ), patch.object(
                excel_fill, "_install_checked_workbook"
            ), patch.object(
                excel_fill, "run_process", side_effect=fake_run
            ), patch.dict(
                os.environ, {"WORKPAPER_EXCEL_DAEMON": ""}, clear=False
            ):
                result = excel_fill.fill_excel(
                    template=root / "template.xlsx",
                    data=root / "data.xlsx",
                    out=root / "out.xlsx",
                    profile=root / "profile.json",
                    recalc=True,
                    excel_daemon=excel_daemon_flag,
                )
            return result, captured_envs

    def test_recalc_injects_daemon_env_only_when_enabled(self) -> None:
        enabled_result, enabled_envs = self._run_recalc(
            excel_daemon_flag=True
        )
        self.assertTrue(enabled_result["passed"])
        self.assertEqual(enabled_envs, [{"WORKPAPER_EXCEL_DAEMON": "1"}])
        disabled_result, disabled_envs = self._run_recalc(
            excel_daemon_flag=False
        )
        self.assertTrue(disabled_result["passed"])
        self.assertEqual(disabled_envs, [None])


if __name__ == "__main__":
    unittest.main()
