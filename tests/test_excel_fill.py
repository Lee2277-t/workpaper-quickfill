from __future__ import annotations

import json
import sys
import tempfile
import textwrap
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from workpaper_quickfill.excel_fill import _discover_tools, fill_excel


class ExcelDispatchTests(unittest.TestCase):
    def test_expense_error_never_retries_as_cells(self):
        from workpaper_quickfill.cli import build_parser, dispatch

        with tempfile.TemporaryDirectory() as temp:
            profile = Path(temp) / "profile.json"
            args = build_parser().parse_args([
                "fill", "--template", "t.xlsx", "--data", "d.xlsx",
                "--out", "out.xlsx", "--profile", str(profile),
            ])
            for kind in ("subject", "expense"):
                profile.write_text(json.dumps({"kind": kind}), "utf8")
                with self.subTest(kind=kind), patch(
                    "workpaper_quickfill.expense_fill.fill_expense_from_args",
                    side_effect=RuntimeError("engine failed"),
                ), patch("workpaper_quickfill.excel_fill.fill_excel") as cells:
                    with self.assertRaisesRegex(RuntimeError, "engine failed"):
                        dispatch(args)
                    cells.assert_not_called()


def _make_template(path: Path) -> None:
    wb = Workbook()
    cover = wb.active
    cover.title = "封面"
    cover["A1"] = "底稿"
    cover["B4"] = "旧值"
    cover["C2"] = "=1+1"
    cover.merge_cells("D2:E2")
    detail = wb.create_sheet("明细")
    detail.append(["名称", "金额", "文本"])
    wb.save(path)


def _make_source(path: Path, *, headers: list[str] | None = None, rows=None) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "源"
    ws.append(headers or ["名称", "金额", "文本"])
    for row in rows or [
        ["甲公司", 123.45, "001"],
        ["乙公司", 200, "002"],
        [None, None, None],
    ]:
        ws.append(row)
    wb.save(path)


def _make_profile(path: Path) -> None:
    profile = {
        "version": 1,
        "kind": "cells",
        "source": {"sheet": "源", "headerRow": 1},
        "fixed": [
            {"sheet": "封面", "cell": "B2", "value": "测试客户"},
            {"sheet": "封面", "cell": "B3", "source": "源!B2"},
            {"sheet": "封面", "cell": "B5", "source": "源!B2", "text": True},
            {"sheet": "封面", "cell": "B4", "previous": "旧值", "value": "新值"},
        ],
        "rows": [
            {
                "sheet": "明细",
                "firstDataRow": 2,
                "lastDataRow": 4,
                "columns": {"name": "名称", "amount": "金额", "code": "文本"},
                "map": [
                    {"target": "A", "from": "name", "type": "text"},
                    {"target": "B", "from": "amount", "type": "number"},
                    {"target": "C", "from": "code", "type": "text"},
                ],
            }
        ],
    }
    path.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")


def _tools_available() -> bool:
    try:
        _discover_tools()
        return True
    except Exception:
        return False


class ExcelFillTests(unittest.TestCase):
    def _fixture(self, root: Path) -> tuple[Path, Path, Path]:
        template = root / "template.xlsx"
        data = root / "data.xlsx"
        profile = root / "profile.json"
        _make_template(template)
        _make_source(data)
        _make_profile(profile)
        return template, data, profile

    def test_fill_cells_fixed_and_rows_preserves_formula_merge(self) -> None:
        if not _tools_available():
            self.skipTest("workpaper-verifier 工具不可用")
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile = self._fixture(root)
            before_template = template.read_bytes()
            before_data = data.read_bytes()
            out = root / "out.xlsx"
            result = fill_excel(
                template=template,
                data=data,
                out=out,
                profile=profile,
                verify=False,
            )
            self.assertTrue(result["passed"], msg=result.get("failures"))
            self.assertEqual(result["exitCode"], 0)
            self.assertTrue(result["fill"]["succeeded"])
            self.assertEqual(result["fill"]["writtenCells"], 10)
            self.assertEqual(result["fill"]["verifiedCells"], 10)
            self.assertEqual(template.read_bytes(), before_template)
            self.assertEqual(data.read_bytes(), before_data)
            wb = load_workbook(out, data_only=False)
            self.assertEqual(wb["封面"]["B2"].value, "测试客户")
            self.assertEqual(wb["封面"]["B3"].value, 123.45)
            self.assertEqual(wb["封面"]["B4"].value, "新值")
            self.assertEqual(wb["封面"]["B5"].value, "123.45")
            self.assertEqual(wb["封面"]["C2"].value, "=1+1")
            self.assertIn("D2:E2", [str(rng) for rng in wb["封面"].merged_cells.ranges])
            self.assertEqual(wb["明细"]["A2"].value, "甲公司")
            self.assertEqual(wb["明细"]["B2"].value, 123.45)
            self.assertEqual(wb["明细"]["C2"].value, "001")
            self.assertEqual(wb["明细"]["A3"].value, "乙公司")
            self.assertEqual(wb["明细"]["B3"].value, 200)
            self.assertEqual(wb["明细"]["A4"].value, None)

    def test_dry_run_only_plans_and_writes_nothing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile = self._fixture(root)
            out = root / "nested" / "out.xlsx"
            result = fill_excel(
                template=template,
                data=data,
                out=out,
                profile=profile,
                dry_run=True,
            )
            self.assertTrue(result["passed"], msg=result.get("failures"))
            self.assertTrue(result["dryRun"])
            self.assertFalse(result["fill"]["attempted"])
            self.assertEqual(result["plan"]["cellCount"], 10)
            self.assertFalse(out.exists())
            self.assertFalse(out.parent.exists())

    def test_fixed_targets_formula_merge_nonempty_and_previous_are_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile = self._fixture(root)
            base = json.loads(profile.read_text(encoding="utf-8"))
            cases = [
                (
                    "formula",
                    {"sheet": "封面", "cell": "C2", "value": "x"},
                    "excel_target_formula",
                ),
                (
                    "merged",
                    {"sheet": "封面", "cell": "D2", "value": "x"},
                    "excel_target_merged",
                ),
                (
                    "nonempty",
                    {"sheet": "封面", "cell": "A1", "value": "x"},
                    "excel_target_not_empty",
                ),
                (
                    "previous",
                    {"sheet": "封面", "cell": "B4", "previous": "别的旧值", "value": "x"},
                    "excel_previous_mismatch",
                ),
            ]
            for label, fixed_rule, expected_type in cases:
                with self.subTest(label=label):
                    trial = dict(base)
                    trial["rows"] = []
                    trial["fixed"] = [fixed_rule]
                    trial_path = root / f"{label}.json"
                    trial_path.write_text(
                        json.dumps(trial, ensure_ascii=False), encoding="utf-8"
                    )
                    out = root / f"{label}.xlsx"
                    result = fill_excel(
                        template=template,
                        data=data,
                        out=out,
                        profile=trial_path,
                        verify=False,
                    )
                    self.assertFalse(result["passed"])
                    self.assertEqual(result["exitCode"], 2)
                    self.assertIn(
                        expected_type,
                        {item["type"] for item in result["failures"]},
                    )
                    self.assertFalse(out.exists())

    def test_source_header_missing_and_duplicate_are_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile = self._fixture(root)
            base = json.loads(profile.read_text(encoding="utf-8"))
            base["fixed"] = []
            base["source"] = {"sheet": "源", "headerRow": 1}
            base["rows"][0]["columns"] = {"name": "不存在", "amount": "金额"}
            base["rows"][0]["map"] = [{"target": "A", "from": "name", "type": "text"}]
            missing_profile = root / "missing-header.json"
            missing_profile.write_text(
                json.dumps(base, ensure_ascii=False), encoding="utf-8"
            )
            r1 = fill_excel(
                template=template,
                data=data,
                out=root / "missing.xlsx",
                profile=missing_profile,
                verify=False,
            )
            self.assertEqual(
                {item["type"] for item in r1["failures"]},
                {"excel_source_header_missing"},
            )

            duplicate_data = root / "duplicate.xlsx"
            _make_source(
                duplicate_data,
                headers=["名称", "金额", "名称"],
                rows=[["甲公司", 1, "x"]],
            )
            duplicate_profile = root / "duplicate-header.json"
            duplicate = json.loads(json.dumps(base))
            duplicate["rows"][0]["columns"] = {"name": "名称", "amount": "金额"}
            duplicate["rows"][0]["map"] = [{"target": "A", "from": "name", "type": "text"}]
            duplicate_profile.write_text(
                json.dumps(duplicate, ensure_ascii=False), encoding="utf-8"
            )
            r2 = fill_excel(
                template=template,
                data=duplicate_data,
                out=root / "duplicate-out.xlsx",
                profile=duplicate_profile,
                verify=False,
            )
            self.assertEqual(
                {item["type"] for item in r2["failures"]},
                {"excel_source_header_duplicate"},
            )

    def test_row_overflow_is_rejected_before_writing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile = self._fixture(root)
            rules = json.loads(profile.read_text(encoding="utf-8"))
            rules["fixed"] = []
            rules["rows"][0]["lastDataRow"] = 2  # two source rows, one slot
            overflow = root / "overflow.json"
            overflow.write_text(json.dumps(rules, ensure_ascii=False), encoding="utf-8")
            out = root / "out.xlsx"
            result = fill_excel(
                template=template,
                data=data,
                out=out,
                profile=overflow,
                verify=False,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertIn(
                "excel_row_overflow",
                {item["type"] for item in result["failures"]},
            )
            self.assertFalse(result["fill"]["attempted"])
            self.assertFalse(out.exists())

    def test_existing_output_requires_overwrite(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile = self._fixture(root)
            out = root / "out.xlsx"
            out.write_bytes(b"existing")
            result = fill_excel(
                template=template,
                data=data,
                out=out,
                profile=profile,
                verify=False,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertEqual(
                [item["type"] for item in result["failures"]],
                ["excel_output_exists"],
            )
            self.assertEqual(out.read_bytes(), b"existing")

    def test_error_cells_and_unsafe_conversions_are_blocked(self) -> None:
        for case in ("fixed", "rows", "precision", "previous", "comma", "uncached"):
            with self.subTest(case=case), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                template, data, profile = self._fixture(root)
                cfg = json.loads(profile.read_text("utf-8"))
                book = load_workbook(data)
                if case == "previous":
                    cfg["fixed"][3]["previous"] = True
                elif case == "fixed":
                    book.active["B2"] = "#DIV/0!"
                else:
                    book.active["B3"] = {
                        "rows": "#REF!", "precision": "1234567890123456",
                        "comma": "12,34", "uncached": "=1+1",
                    }[case]
                book.save(data)
                profile.write_text(json.dumps(cfg), "utf-8")
                r = fill_excel(template=template, data=data, profile=profile,
                               out=root / "out.xlsx", dry_run=True)
                self.assertEqual(r["exitCode"], 2, case)

    def test_count_alone_cannot_prove_correct_values(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile = self._fixture(root)
            tools = self._make_fake_tools(root, verify_pass=True)
            script = tools / "xlsx_fast.py"
            script.write_text(script.read_text("utf-8").replace(
                "print(json.dumps", "shutil.copyfile(args.template, args.output)\nprint(json.dumps"
            ), "utf-8")
            out = root / "out.xlsx"
            r = fill_excel(template=template, data=data, profile=profile, out=out, verifier=tools)
            self.assertEqual(r["exitCode"], 1)
            self.assertFalse(out.exists())
            self.assertEqual(r["failures"][0]["type"], "excel_readback_mismatch")

    def test_incomplete_verification_cannot_publish(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile = self._fixture(root)
            tools = self._make_fake_tools(root, verify_pass=True)
            (tools / "audit_verify.py").write_text("""print('{"passed":true}')""", "utf-8")
            out = root / "out.xlsx"
            r = fill_excel(template=template, data=data, profile=profile, out=out, verifier=tools)
            self.assertEqual(r["failures"][0]["type"], "excel_verification_incomplete")
            self.assertFalse(out.exists())

    def test_real_verifier_runs_after_fill(self) -> None:
        if not _tools_available():
            self.skipTest("workpaper-verifier 工具不可用")
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile = self._fixture(root)
            out = root / "out.xlsx"
            result = fill_excel(
                template=template,
                data=data,
                out=out,
                profile=profile,
                verify=True,
                stale_years=[2024],
            )
            self.assertTrue(result["passed"], msg=result.get("failures"))
            self.assertIsNotNone(result["verification"])
            self.assertTrue(result["verification"]["passed"])
            self.assertIn("--stale-year", result["verificationCommand"])
            self.assertTrue(out.is_file())

    def _make_fake_tools(self, root: Path, *, verify_pass: bool) -> Path:
        tool_dir = root / "fake-tools"
        tool_dir.mkdir()
        record = root / "audit-record.json"
        (tool_dir / "xlsx_fast.py").write_text(
            textwrap.dedent(
                """
                import argparse, json, shutil
                parser = argparse.ArgumentParser()
                sub = parser.add_subparsers(dest="cmd")
                p = sub.add_parser("patch")
                p.add_argument("--template", required=True)
                p.add_argument("--output", required=True)
                p.add_argument("--manifest", required=True)
                args = parser.parse_args()
                with open(args.manifest, "r", encoding="utf-8") as handle:
                    manifest = json.load(handle)
                count = sum(len(items) for items in manifest.values())
                from openpyxl import load_workbook
                wb = load_workbook(args.template)
                for sheet, items in manifest.items():
                    for item in items:
                        wb[sheet][item["cell"]] = item["value"]
                wb.save(args.output)
                print(json.dumps({"ok": True, "writtenCells": count}))
                """
            ),
            encoding="utf-8",
        )
        (tool_dir / "audit_verify.py").write_text(
            textwrap.dedent(
                f"""
                import json, sys
                from pathlib import Path
                Path({str(record)!r}).write_text(
                    json.dumps(sys.argv, ensure_ascii=False), encoding="utf-8"
                )
                names = ["formulaPreservation", "sumRanges", "excelErrors", "placeholders",
                         "staleYear", "cutoffTrailingDates"]
                checks = {{key: {{"checked": True, "passed": True}} for key in names}}
                print(json.dumps({{"passed": {verify_pass!r}, "failures": [], "checks": checks}}))
                sys.exit({0 if verify_pass else 1})
                """
            ),
            encoding="utf-8",
        )
        return tool_dir

    def test_fake_verifier_json_pass_and_fail_are_parsed(self) -> None:
        for verify_pass in (True, False):
            with self.subTest(verify_pass=verify_pass):
                with tempfile.TemporaryDirectory() as tmp:
                    root = Path(tmp)
                    template, data, profile = self._fixture(root)
                    tools = self._make_fake_tools(root, verify_pass=verify_pass)
                    result = fill_excel(
                        template=template,
                        data=data,
                        out=root / "out.xlsx",
                        profile=profile,
                        verify=True,
                        verifier=tools,
                        stale_years=["2023"],
                        cutoff="2026-12-31",
                    )
                    self.assertIsNotNone(result["verification"])
                    self.assertEqual(
                        result["verification"]["passed"], verify_pass
                    )
                    argv = json.loads((root / "audit-record.json").read_text("utf-8"))
                    self.assertIn("verify", argv)
                    self.assertIn("--delivered", argv)
                    self.assertIn("--template", argv)
                    self.assertIn("--cutoff", argv)
                    self.assertEqual(argv[argv.index("--stale-year") + 1], "2023")
                    if verify_pass:
                        self.assertTrue(result["passed"])
                    else:
                        self.assertFalse(result["passed"])
                        self.assertEqual(result["exitCode"], 1)
                        self.assertIn(
                            "excel_verification_failed",
                            {item["type"] for item in result["failures"]},
                        )
                        self.assertFalse(result["fill"]["succeeded"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
