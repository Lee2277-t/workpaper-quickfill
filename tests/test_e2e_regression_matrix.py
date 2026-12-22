"""R5 end-to-end regression matrix (W1-W4, C1-C4, E1-E4, S1-S4).

Every fixture is synthetic and created inside a temporary directory.  No
desktop Excel/Word COM is started and no client file is read.  All rejection
paths assert three things together: no new output is installed, a pre-existing
delivery keeps its SHA-256 (and the delivery directory keeps the same entry
set), and the template/data/profile inputs keep their SHA-256.
"""

from __future__ import annotations

import hashlib
import json
import sys
import tempfile
import textwrap
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook, load_workbook

_TESTS_DIR = str(Path(__file__).resolve().parent)
if _TESTS_DIR not in sys.path:
    sys.path.insert(0, _TESTS_DIR)

import test_excel_fill as cells  # noqa: E402
import test_profit_fill as profit  # noqa: E402
import test_word_fill as word  # noqa: E402
from _expense_fixture import build_he_fixture  # noqa: E402
from workpaper_quickfill.docx_scan import scan_docx  # noqa: E402
from workpaper_quickfill.excel_fill import fill_excel  # noqa: E402
from workpaper_quickfill.expense_fill import (  # noqa: E402
    _resolve_expense_home,
    _resolve_node,
    fill_expense,
)
from workpaper_quickfill.runner import (  # noqa: E402
    ProcessResult,
    run_process as _real_run_process,
)
from workpaper_quickfill.word_fill import fill_word  # noqa: E402


_VERIFY_CHECK_NAMES = (
    "formulaPreservation",
    "vbaMacro",
    "excelErrors",
    "sumRanges",
    "placeholders",
    "staleYear",
    "cutoffTrailingDates",
    "tieout",
)

_FAKE_XLSX_FAST = textwrap.dedent(
    """
    import argparse, json
    from openpyxl import load_workbook

    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="cmd")
    patch = sub.add_parser("patch")
    patch.add_argument("--template", required=True)
    patch.add_argument("--output", required=True)
    patch.add_argument("--manifest", required=True)
    args = parser.parse_args()
    with open(args.manifest, "r", encoding="utf-8") as handle:
        manifest = json.load(handle)
    count = sum(len(items) for items in manifest.values())
    wb = load_workbook(args.template)
    for sheet, items in manifest.items():
        for item in items:
            wb[sheet][item["cell"]] = item["value"]
    wb.save(args.output)
    print(json.dumps({"ok": True, "writtenCells": count}))
    """
)

_AUDIT_VERIFY_TEMPLATE = textwrap.dedent(
    """
    import json
    import sys
    from pathlib import Path

    spec = json.loads(Path(__SPEC_PATH__).read_text(encoding="utf-8"))
    print(json.dumps(spec["report"], ensure_ascii=False))
    sys.exit(int(spec["exitCode"]))
    """
)


def _sha256(path: Path | str) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _snapshot(paths) -> dict[str, str]:
    return {str(Path(path)): _sha256(path) for path in paths}


def _tree_snapshot(directory: Path | str) -> dict[str, str]:
    directory = Path(directory)
    if not directory.exists():
        return {}
    snapshot: dict[str, str] = {}
    for path in sorted(directory.rglob("*")):
        relative = path.relative_to(directory).as_posix()
        snapshot[relative] = _sha256(path) if path.is_file() else "<dir>"
    return snapshot


def _assert_inputs_unchanged(test: unittest.TestCase, before: dict[str, str]) -> None:
    for path, digest in before.items():
        test.assertTrue(Path(path).is_file(), f"输入文件缺失：{path}")
        test.assertEqual(_sha256(path), digest, f"输入文件被修改：{path}")


def _assert_delivery_unchanged(
    test: unittest.TestCase,
    before: dict[str, str],
    directory: Path,
    old: Path | None = None,
    old_sha: str | None = None,
) -> None:
    test.assertEqual(
        _tree_snapshot(directory),
        before,
        f"输出目录的条目或内容发生变化：{directory}",
    )
    if old is not None:
        test.assertTrue(old.is_file(), f"旧交付件缺失：{old}")
        test.assertEqual(_sha256(old), old_sha, f"旧交付件被改写：{old}")


def _assert_no_assessment(test: unittest.TestCase, result: dict) -> None:
    test.assertNotIn("assessment", result, "Word/cells 分支按契约不返回 assessment")


def _assert_assessment(
    test: unittest.TestCase,
    result: dict,
    *,
    phase: str,
    status: str,
    tied: bool,
    consistent: bool,
) -> dict:
    test.assertIn("assessment", result)
    assessment = result["assessment"]
    test.assertEqual(assessment["schema"], "wqf.assessment.v1")
    test.assertEqual(assessment["phase"], phase)
    test.assertEqual(assessment["status"], status)
    test.assertIs(assessment["tied"], tied)
    test.assertIs(assessment["consistent"], consistent)
    test.assertIsInstance(assessment["exceptions"], list)
    return assessment


def _verification_checks(**overrides) -> dict:
    checks = {name: {"checked": True, "passed": True} for name in _VERIFY_CHECK_NAMES}
    checks.update(overrides)
    return checks


def _write_fake_tools(root: Path, report: dict, exit_code: int = 0) -> Path:
    tool_dir = root / "fake-tools"
    tool_dir.mkdir(parents=True, exist_ok=True)
    spec_path = root / "verifier-spec.json"
    spec_path.write_text(
        json.dumps({"report": report, "exitCode": exit_code}, ensure_ascii=False),
        encoding="utf-8",
    )
    (tool_dir / "xlsx_fast.py").write_text(_FAKE_XLSX_FAST, encoding="utf-8")
    (tool_dir / "excel_batch.ps1").write_text(
        "# test stub; never executed because run_process is patched\n",
        encoding="utf-8",
    )
    script = _AUDIT_VERIFY_TEMPLATE.replace("__SPEC_PATH__", repr(str(spec_path)))
    (tool_dir / "audit_verify.py").write_text(script, encoding="utf-8")
    return tool_dir


def _fake_expense_process(command):
    """Simulate excel_batch fill-batch without COM; let Node/verifier run."""

    if "fill-batch" not in command:
        return _real_run_process(command)
    manifest = json.loads(Path(command[-1]).read_text("utf-8"))
    results = []
    for job in manifest["jobs"]:
        book = load_workbook(job["templatePath"])
        count = 0
        for task in job["sheets"]:
            for row in task["plan"]:
                for cell in row["cells"]:
                    book[task["sheet"]].cell(
                        row["row"] + 1, cell["col"] + 1, cell["value"]
                    )
                    count += 1
        book.save(job["outputPath"])
        results.append(
            {
                "ok": True,
                "writtenCells": count,
                "errorCount": 0,
                "formulaCount": 0,
            }
        )
    return ProcessResult(0, json.dumps({"results": results}), "", command)


def _expense_patches():
    return (
        patch("workpaper_quickfill.expense_fill.run_process", _fake_expense_process),
        patch(
            "workpaper_quickfill.expense_fill._resolve_powershell",
            return_value="powershell",
        ),
    )


class WordEndToEndTests(unittest.TestCase):
    def _word_fixture(self, root: Path):
        inputs = root / "inputs"
        inputs.mkdir()
        template, data, profile, _ = word.WordFillTests()._fixture(inputs)
        return template, data, profile, root / "delivery"

    def test_w1_word_groups_keep_their_own_values_and_dry_run_preserves_inputs(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, delivery = self._word_fixture(root)
            inputs_before = _snapshot((template, data, profile))

            dry = fill_word(
                template=template, data=data, profile=profile,
                out_dir=delivery, dry_run=True,
            )
            self.assertTrue(dry["passed"], dry["failures"])
            self.assertEqual(dry["exitCode"], 0)
            self.assertTrue(dry["dryRun"])
            self.assertFalse(delivery.exists())
            _assert_no_assessment(self, dry)
            _assert_inputs_unchanged(self, inputs_before)

            result = fill_word(
                template=template, data=data, profile=profile, out_dir=delivery
            )
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            self.assertEqual(result["fill"]["docxCount"], 2)
            _assert_no_assessment(self, result)
            self.assertFalse((delivery / "丙公司.docx").exists())
            names = {path.name for path in delivery.glob("*.docx")}
            self.assertEqual(
                names, {"甲公司.docx", "乙公司.docx", "全部合并打印版.docx"}
            )
            first = scan_docx(
                delivery / "甲公司.docx", placeholder_patterns=[], stale_years=[]
            )["flatText"]
            second = scan_docx(
                delivery / "乙公司.docx", placeholder_patterns=[], stale_years=[]
            )["flatText"]
            self.assertIn("甲公司", first)
            self.assertIn("100.00", first)
            self.assertNotIn("200.00", first)
            self.assertIn("乙公司", second)
            self.assertIn("200.00", second)
            self.assertNotIn("100.00", second)
            for text in (first, second):
                self.assertNotIn("丙公司", text)
            _assert_inputs_unchanged(self, inputs_before)

    def test_w2_word_unit_suffix_stale_year_and_header_placeholder_fail_closed(self):
        # 1. A number_2 source value carrying a unit suffix is rejected at plan.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, delivery = self._word_fixture(root)
            book = load_workbook(data)
            book.active["B2"] = "100万元"
            book.save(data)
            inputs_before = _snapshot((template, data, profile))
            delivery_before = _tree_snapshot(delivery)
            result = fill_word(
                template=template, data=data, profile=profile,
                out_dir=delivery, dry_run=True,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertIn(
                "word_source_invalid", {f["type"] for f in result["failures"]}
            )
            self.assertFalse(delivery.exists())
            _assert_no_assessment(self, result)
            _assert_delivery_unchanged(self, delivery_before, delivery)
            _assert_inputs_unchanged(self, inputs_before)

        # 2. A stale year in the template body blocks installation.  The scanner
        # concatenates paragraph text, so the year is placed first to avoid
        # being glued to the preceding amount's trailing digit.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, delivery = self._word_fixture(root)
            doc = Document(template)
            doc.paragraphs[0].insert_paragraph_before("2024年度")
            doc.save(template)
            delivery.mkdir()
            old = delivery / "甲公司.docx"
            old.write_bytes(b"approved")
            inputs_before = _snapshot((template, data, profile))
            old_sha = _sha256(old)
            delivery_before = _tree_snapshot(delivery)
            result = fill_word(
                template=template, data=data, profile=profile, out_dir=delivery,
                overwrite=True, stale_years=[2024],
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 1)
            self.assertIn(
                "word_stale_year", {f["type"] for f in result["failures"]}
            )
            _assert_no_assessment(self, result)
            _assert_delivery_unchanged(self, delivery_before, delivery, old, old_sha)
            _assert_inputs_unchanged(self, inputs_before)

        # 3. Word has no explicit placeholder-retention switch: a header
        # placeholder left untouched blocks installation.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, delivery = self._word_fixture(root)
            doc = Document(template)
            doc.sections[0].header.paragraphs[0].text = "{{company}}"
            doc.save(template)
            delivery.mkdir()
            old = delivery / "甲公司.docx"
            old.write_bytes(b"approved")
            inputs_before = _snapshot((template, data, profile))
            old_sha = _sha256(old)
            delivery_before = _tree_snapshot(delivery)
            result = fill_word(
                template=template, data=data, profile=profile, out_dir=delivery,
                overwrite=True,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 1)
            self.assertIn(
                "word_placeholder_left", {f["type"] for f in result["failures"]}
            )
            _assert_no_assessment(self, result)
            _assert_delivery_unchanged(self, delivery_before, delivery, old, old_sha)
            _assert_inputs_unchanged(self, inputs_before)

    def test_w3_word_half_cent_rounding_is_deterministic(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, _ = self._word_fixture(root)
            book = load_workbook(data)
            book.active["B2"] = 100.125
            book.active["B3"] = 100.124
            book.save(data)
            inputs_before = _snapshot((template, data, profile))
            runs = []
            for label in ("run-a", "run-b"):
                out_dir = root / label
                result = fill_word(
                    template=template, data=data, profile=profile, out_dir=out_dir
                )
                self.assertTrue(result["passed"], result["failures"])
                self.assertEqual(result["exitCode"], 0)
                self.assertTrue(result["verification"]["passed"])
                _assert_no_assessment(self, result)
                texts = {
                    path.name: scan_docx(
                        path, placeholder_patterns=[], stale_years=[]
                    )["flatText"]
                    for path in sorted(out_dir.glob("*.docx"))
                    if path.name != "全部合并打印版.docx"
                }
                runs.append(texts)
            self.assertEqual(runs[0], runs[1])
            self.assertIn("100.13", runs[0]["甲公司.docx"])
            self.assertNotIn("100.12", runs[0]["甲公司.docx"])
            self.assertIn("100.12", runs[0]["乙公司.docx"])
            self.assertNotIn("100.13", runs[0]["乙公司.docx"])
            _assert_inputs_unchanged(self, inputs_before)

    def test_w4_word_collision_and_no_verify_are_not_clean_delivery(self):
        # A. Existing target without --overwrite is rejected and preserved.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, delivery = self._word_fixture(root)
            delivery.mkdir()
            old = delivery / "甲公司.docx"
            old.write_bytes(b"approved")
            inputs_before = _snapshot((template, data, profile))
            old_sha = _sha256(old)
            delivery_before = _tree_snapshot(delivery)
            result = fill_word(
                template=template, data=data, profile=profile, out_dir=delivery,
                overwrite=False,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertIn(
                "word_output_exists", {f["type"] for f in result["failures"]}
            )
            _assert_no_assessment(self, result)
            _assert_delivery_unchanged(self, delivery_before, delivery, old, old_sha)
            _assert_inputs_unchanged(self, inputs_before)

        # B. verify=False writes files but has no audit result and no
        # assessment; it must not be read as a reviewed clean delivery.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, delivery = self._word_fixture(root)
            inputs_before = _snapshot((template, data, profile))
            result = fill_word(
                template=template, data=data, profile=profile, out_dir=delivery,
                verify=False,
            )
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            self.assertTrue(result["fill"]["succeeded"])
            self.assertIsNone(result["verification"])
            _assert_no_assessment(self, result)
            self.assertEqual(
                {path.name for path in delivery.glob("*.docx")},
                {"甲公司.docx", "乙公司.docx", "全部合并打印版.docx"},
            )
            _assert_inputs_unchanged(self, inputs_before)


class CellsEndToEndTests(unittest.TestCase):
    def _cells_fixture(self, root: Path):
        inputs = root / "inputs"
        inputs.mkdir()
        template, data, profile = cells.ExcelFillTests()._fixture(inputs)
        delivery = root / "delivery"
        return template, data, profile, delivery, delivery / "out.xlsx"

    def test_c1_cells_dry_run_and_audit_failure_keep_old_delivery_sha(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, delivery, out = self._cells_fixture(root)
            delivery.mkdir()
            out.write_bytes(b"old-delivery")
            inputs_before = _snapshot((template, data, profile))
            old_sha = _sha256(out)
            delivery_before = _tree_snapshot(delivery)

            dry = fill_excel(
                template=template, data=data, out=out, profile=profile, dry_run=True
            )
            self.assertTrue(dry["passed"], dry["failures"])
            self.assertEqual(dry["exitCode"], 0)
            self.assertTrue(dry["dryRun"])
            self.assertFalse(dry["fill"]["attempted"])
            _assert_no_assessment(self, dry)
            _assert_delivery_unchanged(self, delivery_before, delivery, out, old_sha)
            _assert_inputs_unchanged(self, inputs_before)

            tools = _write_fake_tools(
                root,
                {
                    "passed": False,
                    "checks": _verification_checks(),
                    "failures": [{"type": "placeholder_residual"}],
                    "warnings": [],
                },
                1,
            )
            result = fill_excel(
                template=template, data=data, out=out, profile=profile,
                overwrite=True, verifier=tools,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 1)
            self.assertIn(
                "excel_verification_failed",
                {f["type"] for f in result["failures"]},
            )
            _assert_no_assessment(self, result)
            _assert_delivery_unchanged(self, delivery_before, delivery, out, old_sha)
            _assert_inputs_unchanged(self, inputs_before)

    def test_c2_cells_contradictory_or_incomplete_audit_is_rejected(self):
        missing = _verification_checks()
        missing.pop("formulaPreservation")
        cases = [
            (
                "exit-mismatch",
                {
                    "passed": True,
                    "checks": _verification_checks(),
                    "failures": [],
                    "warnings": [],
                },
                1,
                "excel_verification_failed",
            ),
            (
                "missing-check",
                {
                    "passed": True,
                    "checks": missing,
                    "failures": [],
                    "warnings": [],
                },
                0,
                "excel_verification_incomplete",
            ),
        ]
        for label, report, exit_code, expected in cases:
            with self.subTest(label=label), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                template, data, profile, delivery, out = self._cells_fixture(root)
                delivery.mkdir()
                out.write_bytes(b"old-delivery")
                inputs_before = _snapshot((template, data, profile))
                old_sha = _sha256(out)
                delivery_before = _tree_snapshot(delivery)
                tools = _write_fake_tools(root, report, exit_code)
                result = fill_excel(
                    template=template, data=data, out=out, profile=profile,
                    overwrite=True, verifier=tools,
                )
                self.assertFalse(result["passed"])
                self.assertEqual(result["exitCode"], 1)
                self.assertIn(expected, {f["type"] for f in result["failures"]})
                _assert_no_assessment(self, result)
                _assert_delivery_unchanged(
                    self, delivery_before, delivery, out, old_sha
                )
                _assert_inputs_unchanged(self, inputs_before)


    def test_c3_cells_unit_suffix_and_duplicate_target_are_rejected_before_engine(self):
        # A. A number-typed source value with a unit suffix is rejected at plan.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, _, out = self._cells_fixture(root)
            cells._make_source(data, rows=[["甲公司", "100元", "001"]])
            inputs_before = _snapshot((template, data, profile))
            root_before = _tree_snapshot(root)
            with patch("workpaper_quickfill.excel_fill.run_process") as engine:
                result = fill_excel(
                    template=template, data=data, out=out, profile=profile
                )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertIn(
                "excel_source_value_invalid",
                {f["type"] for f in result["failures"]},
            )
            self.assertFalse(result["fill"]["attempted"])
            self.assertFalse(out.exists())
            engine.assert_not_called()
            _assert_no_assessment(self, result)
            self.assertEqual(_tree_snapshot(root), root_before)
            _assert_inputs_unchanged(self, inputs_before)

        # B. Two fixed rules writing the same target cell are rejected.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, _, out = self._cells_fixture(root)
            config = json.loads(profile.read_text("utf-8"))
            config["fixed"] = [
                {"sheet": "封面", "cell": "B2", "value": "a"},
                {"sheet": "封面", "cell": "B2", "value": "b"},
            ]
            config["rows"] = []
            profile.write_text(
                json.dumps(config, ensure_ascii=False), encoding="utf-8"
            )
            inputs_before = _snapshot((template, data, profile))
            root_before = _tree_snapshot(root)
            with patch("workpaper_quickfill.excel_fill.run_process") as engine:
                result = fill_excel(
                    template=template, data=data, out=out, profile=profile
                )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertIn(
                "excel_duplicate_target",
                {f["type"] for f in result["failures"]},
            )
            self.assertFalse(result["fill"]["attempted"])
            self.assertFalse(out.exists())
            engine.assert_not_called()
            _assert_no_assessment(self, result)
            self.assertEqual(_tree_snapshot(root), root_before)
            _assert_inputs_unchanged(self, inputs_before)

    def test_c4_cells_stale_year_and_placeholder_failure_block_install(self):
        scenarios = [
            (
                "stale-year",
                {"staleYear": {"checked": True, "passed": False}},
                {"stale_years": [2024]},
            ),
            (
                "placeholder",
                {"placeholders": {"checked": True, "passed": False}},
                {},
            ),
        ]
        for label, override, kwargs in scenarios:
            with self.subTest(label=label), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                template, data, profile, delivery, out = self._cells_fixture(root)
                delivery.mkdir()
                out.write_bytes(b"old-delivery")
                inputs_before = _snapshot((template, data, profile))
                old_sha = _sha256(out)
                delivery_before = _tree_snapshot(delivery)
                tools = _write_fake_tools(
                    root,
                    {
                        "passed": False,
                        "checks": _verification_checks(**override),
                        "failures": [],
                        "warnings": [],
                    },
                    1,
                )
                result = fill_excel(
                    template=template, data=data, out=out, profile=profile,
                    overwrite=True, verifier=tools, **kwargs,
                )
                self.assertFalse(result["passed"])
                self.assertEqual(result["exitCode"], 1)
                self.assertIn(
                    "excel_verification_failed",
                    {f["type"] for f in result["failures"]},
                )
                _assert_no_assessment(self, result)
                _assert_delivery_unchanged(
                    self, delivery_before, delivery, out, old_sha
                )
                _assert_inputs_unchanged(self, inputs_before)


class ExpenseEndToEndTests(unittest.TestCase):
    def _expense_fixture(self, root: Path):
        inputs = root / "inputs"
        inputs.mkdir()
        fx = build_he_fixture(inputs, clean=True)
        delivery = root / "delivery"
        return fx, delivery, delivery / "out.xlsx"

    def test_e1_expense_plan_rejects_year_mismatch_and_bad_month(self):
        self.assertIsNotNone(_resolve_node(), "E1 需要本机 Node.js 费用规划器")
        self.assertIsNotNone(
            _resolve_expense_home(), "E1 需要底稿填充助手目录（expense-core.js）"
        )

        # HC runs profit_plan.cjs, which checks the journal year against
        # toc.periodEnd.  Put the journal year in a real "年" column.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            inputs = root / "inputs"
            inputs.mkdir()
            args = profit.make_fixture(inputs, "HC")
            book = load_workbook(args["data"])
            sheet = book.active
            sheet.insert_cols(1)
            sheet["A1"] = "年"
            for row in range(2, sheet.max_row + 1):
                if sheet.cell(row=row, column=7).value not in (None, ""):
                    sheet.cell(row=row, column=1, value=2025)
            book.save(args["data"])
            inputs_before = _snapshot(
                (
                    args["template"],
                    args["data"],
                    args["profile"],
                    inputs / "prior.xlsx",
                )
            )
            result = fill_expense(**args, dry_run=True)
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertIn(
                "excel_expense_plan_failed",
                {f["type"] for f in result["failures"]},
            )
            message = result["failures"][0]["message"]
            self.assertIn("年份", message)
            for amount in ("100.25", "95.25", "40"):
                self.assertNotIn(amount, message)
            self.assertFalse(args["out"].exists())
            assessment = _assert_assessment(
                self, result, phase="plan", status="attention_required",
                tied=False, consistent=True,
            )
            self.assertIn(
                "result.failures",
                {item["id"] for item in assessment["exceptions"]},
            )
            _assert_inputs_unchanged(self, inputs_before)

        # HF has a monthly sheet, so month 13 is rejected as an invalid month.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            inputs = root / "inputs"
            inputs.mkdir()
            args = profit.make_fixture(inputs, "HF")
            book = load_workbook(args["data"])
            book.active["A2"] = 13
            book.save(args["data"])
            inputs_before = _snapshot(
                (
                    args["template"],
                    args["data"],
                    args["profile"],
                    inputs / "prior.xlsx",
                )
            )
            result = fill_expense(**args, dry_run=True)
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertIn(
                "excel_expense_plan_failed",
                {f["type"] for f in result["failures"]},
            )
            message = result["failures"][0]["message"]
            self.assertIn("月份", message)
            for amount in ("100.25", "95.25", "20.1", "40"):
                self.assertNotIn(amount, message)
            self.assertFalse(args["out"].exists())
            _assert_assessment(
                self, result, phase="plan", status="attention_required",
                tied=False, consistent=True,
            )
            _assert_inputs_unchanged(self, inputs_before)

    def test_e2_expense_no_verify_is_partial_but_strict_gate_blocks(self):
        good_report = {
            "passed": True,
            "checks": _verification_checks(),
            "failures": [],
            "warnings": [],
        }

        # Non-strict verify=False: the user explicitly disabled the audit, so
        # the write is allowed, but the result must stay partial and untied.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx, delivery, out = self._expense_fixture(root)
            delivery.mkdir()
            out.write_bytes(b"old-delivery")
            inputs_before = _snapshot(
                (fx["template"], fx["current"], fx["prior"], fx["profile"])
            )
            old_sha = _sha256(out)
            tools = _write_fake_tools(root, good_report, 0)
            patch_process, patch_powershell = _expense_patches()
            with patch_process, patch_powershell:
                result = fill_expense(
                    template=fx["template"], data=fx["current"], out=out,
                    profile=fx["profile"], overwrite=True, verify=False,
                    verifier=tools,
                )
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            self.assertTrue(result["fill"]["succeeded"])
            self.assertIsNone(result["verification"])
            assessment = _assert_assessment(
                self, result, phase="complete", status="partial",
                tied=False, consistent=False,
            )
            self.assertEqual(assessment["exceptions"], [])
            self.assertNotEqual(_sha256(out), old_sha)
            self.assertTrue(out.is_file())
            self.assertEqual(
                load_workbook(out)["管理费用审定表"]["C7"].value, 100
            )
            _assert_inputs_unchanged(self, inputs_before)

        # Strict --require-tie with verify=False must block before installing.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx, delivery, out = self._expense_fixture(root)
            delivery.mkdir()
            out.write_bytes(b"old-delivery")
            inputs_before = _snapshot(
                (fx["template"], fx["current"], fx["prior"], fx["profile"])
            )
            old_sha = _sha256(out)
            delivery_before = _tree_snapshot(delivery)
            tools = _write_fake_tools(root, good_report, 0)
            patch_process, patch_powershell = _expense_patches()
            with patch_process, patch_powershell:
                result = fill_expense(
                    template=fx["template"], data=fx["current"], out=out,
                    profile=fx["profile"], overwrite=True, verify=False,
                    require_tie=True, verifier=tools,
                )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 1)
            self.assertIn(
                "excel_not_tied", {f["type"] for f in result["failures"]}
            )
            self.assertIsNone(result["verification"])
            assessment = _assert_assessment(
                self, result, phase="complete", status="attention_required",
                tied=False, consistent=True,
            )
            self.assertIn(
                "result.failures",
                {item["id"] for item in assessment["exceptions"]},
            )
            not_evaluated = {
                step["id"]
                for step in assessment["steps"]
                if step["status"] in ("not_evaluated", "skipped")
            }
            self.assertIn("verify.independentAudit", not_evaluated)
            _assert_delivery_unchanged(
                self, delivery_before, delivery, out, old_sha
            )
            _assert_inputs_unchanged(self, inputs_before)

    def test_e3_expense_tampered_audit_exit_preserves_old_delivery_sha(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx, delivery, out = self._expense_fixture(root)
            delivery.mkdir()
            out.write_bytes(b"old-delivery")
            inputs_before = _snapshot(
                (fx["template"], fx["current"], fx["prior"], fx["profile"])
            )
            old_sha = _sha256(out)
            delivery_before = _tree_snapshot(delivery)
            tools = _write_fake_tools(
                root,
                {
                    "passed": True,
                    "checks": _verification_checks(),
                    "failures": [],
                    "warnings": [],
                },
                1,
            )
            patch_process, patch_powershell = _expense_patches()
            with patch_process, patch_powershell:
                result = fill_expense(
                    template=fx["template"], data=fx["current"], out=out,
                    profile=fx["profile"], overwrite=True, verifier=tools,
                )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 1)
            self.assertIn(
                "excel_expense_verify_exit_mismatch",
                {f["type"] for f in result["failures"]},
            )
            assessment = _assert_assessment(
                self, result, phase="complete", status="degraded",
                tied=False, consistent=True,
            )
            self.assertTrue(result["verification"]["passed"])
            self.assertTrue(result["verificationEffective"]["rawPassed"])
            self.assertFalse(result["verificationEffective"]["passed"])
            self.assertIn(
                "verify.effective",
                {item["id"] for item in assessment["exceptions"]},
            )
            _assert_delivery_unchanged(
                self, delivery_before, delivery, out, old_sha
            )
            _assert_inputs_unchanged(self, inputs_before)

    def test_e4_expense_explicit_placeholder_acceptance_reaches_clean_and_ties(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx, delivery, out = self._expense_fixture(root)
            book = load_workbook(fx["template"])
            book["目录"]["A20"] = "请填写"
            book.save(fx["template"])
            config = json.loads(fx["profile"].read_text("utf-8"))
            config["verify"].pop("allowPlaceholders", None)
            config["verify"]["allowExistingPlaceholders"] = True
            fx["profile"].write_text(
                json.dumps(config, ensure_ascii=False), encoding="utf-8"
            )
            inputs_before = _snapshot(
                (fx["template"], fx["current"], fx["prior"], fx["profile"])
            )
            report = {
                "passed": False,
                "checks": _verification_checks(
                    placeholders={"checked": True, "passed": False, "hitCount": 1}
                ),
                "failures": [
                    {"type": "placeholder_residual", "location": "目录!A20"}
                ],
                "warnings": [],
            }
            tools = _write_fake_tools(root, report, 1)

            dry = fill_expense(
                template=fx["template"], data=fx["current"], out=out,
                profile=fx["profile"], dry_run=True, verifier=tools,
            )
            self.assertTrue(dry["passed"], dry["failures"])
            self.assertEqual(dry["exitCode"], 0)
            self.assertFalse(out.exists())
            self.assertIsNone(dry["verification"])
            _assert_assessment(
                self, dry, phase="plan", status="clean", tied=False,
                consistent=True,
            )
            self.assertFalse(delivery.exists())
            _assert_inputs_unchanged(self, inputs_before)

            delivery.mkdir()
            out.write_bytes(b"old-delivery")
            old_sha = _sha256(out)
            patch_process, patch_powershell = _expense_patches()
            with patch_process, patch_powershell:
                result = fill_expense(
                    template=fx["template"], data=fx["current"], out=out,
                    profile=fx["profile"], overwrite=True, verifier=tools,
                )
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            assessment = _assert_assessment(
                self, result, phase="complete", status="clean", tied=True,
                consistent=True,
            )
            exceptions = {item["id"]: item for item in assessment["exceptions"]}
            self.assertIn("verify.placeholders", exceptions)
            self.assertEqual(
                exceptions["verify.placeholders"].get("acceptedBy"),
                "verify.allowExistingPlaceholders",
            )
            self.assertEqual(
                result["verificationEffective"]["unchangedPlaceholderCount"], 1
            )
            self.assertFalse(result["verification"]["passed"])
            self.assertTrue(result["verificationEffective"]["passed"])
            self.assertNotEqual(_sha256(out), old_sha)
            self.assertEqual(
                load_workbook(out)["目录"]["A20"].value, "请填写"
            )
            _assert_inputs_unchanged(self, inputs_before)


class SubjectEndToEndTests(unittest.TestCase):
    def _subject_fixture(self, root: Path, *, placeholder: bool = False):
        inputs = root / "inputs"
        inputs.mkdir()
        template = inputs / "template.xlsx"
        data = inputs / "data.xlsx"
        profile = inputs / "profile.json"
        book = Workbook()
        sheet = book.active
        sheet.title = "明细表"
        sheet["A1"] = "项目"
        sheet["B1"] = "备注"
        sheet["C2"] = "=1+1"
        if placeholder:
            sheet["D5"] = "请填写"
        book.save(template)
        source = Workbook()
        source_sheet = source.active
        source_sheet.title = "源数据"
        source_sheet["A1"] = "值"
        source_sheet["A2"] = "测试值"
        source.save(data)
        config = {
            "kind": "subject",
            "subject": "FG",
            "templateId": "abcdef123456",
            "version": 1,
            "source": {"sheet": "源数据"},
            "entries": [
                {"sheet": "明细表", "row": 2, "fields": {"B": "A2"}}
            ],
        }
        profile.write_text(
            json.dumps(config, ensure_ascii=False), encoding="utf-8"
        )
        layout = {
            "name": "测试",
            "code": "FG",
            "toc": {},
            "tables": {
                "明细表": {
                    "columns": {"A": "项目", "B": "备注"},
                    "ranges": [[2, 2, "A,B", ""]],
                    "labels": {},
                }
            },
        }
        delivery = root / "delivery"
        return {
            "template": template,
            "data": data,
            "profile": profile,
            "layout": layout,
            "delivery": delivery,
            "out": delivery / "out.xlsx",
            "root": root,
        }

    def test_s1_subject_complete_clean_ties_and_keeps_inputs_sha(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = self._subject_fixture(root)
            inputs_before = _snapshot(
                (fx["template"], fx["data"], fx["profile"])
            )
            tools = _write_fake_tools(
                root,
                {
                    "passed": True,
                    "checks": _verification_checks(),
                    "failures": [],
                    "warnings": [],
                },
                0,
            )
            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=("abcdef123456", fx["layout"]),
            ):
                dry = fill_expense(
                    template=fx["template"], data=fx["data"], out=fx["out"],
                    profile=fx["profile"], dry_run=True, verifier=tools,
                )
            self.assertTrue(dry["passed"], dry["failures"])
            self.assertEqual(dry["exitCode"], 0)
            self.assertFalse(fx["out"].exists())
            self.assertIsNone(dry["verification"])
            assessment = _assert_assessment(
                self, dry, phase="plan", status="clean", tied=False,
                consistent=True,
            )
            self.assertEqual(assessment["exceptions"], [])
            self.assertFalse(fx["delivery"].exists())
            _assert_inputs_unchanged(self, inputs_before)

            patch_process, patch_powershell = _expense_patches()
            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=("abcdef123456", fx["layout"]),
            ), patch_process, patch_powershell:
                result = fill_expense(
                    template=fx["template"], data=fx["data"], out=fx["out"],
                    profile=fx["profile"], verifier=tools,
                )
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            assessment = _assert_assessment(
                self, result, phase="complete", status="clean", tied=True,
                consistent=True,
            )
            self.assertEqual(assessment["exceptions"], [])
            self.assertTrue(fx["out"].is_file())
            output = load_workbook(fx["out"], data_only=False)
            self.assertEqual(output["明细表"]["B2"].value, "测试值")
            self.assertEqual(output["明细表"]["C2"].value, "=1+1")
            _assert_inputs_unchanged(self, inputs_before)

    def test_s2_subject_unregistered_row_and_out_of_region_column_are_rejected(self):
        cases = [
            (
                "unregistered-row",
                [{"sheet": "明细表", "row": 99, "fields": {"B": "A2"}}],
                "目标行未登记",
            ),
            (
                "out-of-region-column",
                [{"sheet": "明细表", "row": 2, "fields": {"C": "A2"}}],
                "目标列不在空白输入区",
            ),
        ]
        for label, entries, message in cases:
            with self.subTest(label=label), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                fx = self._subject_fixture(root)
                config = json.loads(fx["profile"].read_text("utf-8"))
                config["entries"] = entries
                fx["profile"].write_text(
                    json.dumps(config, ensure_ascii=False), encoding="utf-8"
                )
                inputs_before = _snapshot(
                    (fx["template"], fx["data"], fx["profile"])
                )
                root_before = _tree_snapshot(root)
                with patch(
                    "workpaper_quickfill.subjects.identify",
                    return_value=("abcdef123456", fx["layout"]),
                ):
                    result = fill_expense(
                        template=fx["template"], data=fx["data"], out=fx["out"],
                        profile=fx["profile"], dry_run=True,
                    )
                self.assertFalse(result["passed"])
                self.assertEqual(result["exitCode"], 2)
                self.assertIn(
                    "subject_invalid",
                    {f["type"] for f in result["failures"]},
                )
                self.assertIn(message, result["failures"][0]["message"])
                self.assertFalse(fx["out"].exists())
                assessment = _assert_assessment(
                    self, result, phase="plan", status="attention_required",
                    tied=False, consistent=True,
                )
                self.assertIn(
                    "result.failures",
                    {item["id"] for item in assessment["exceptions"]},
                )
                self.assertEqual(_tree_snapshot(root), root_before)
                _assert_inputs_unchanged(self, inputs_before)

    def test_s3_subject_audit_tamper_and_missing_check_preserve_old_sha(self):
        missing = _verification_checks()
        missing.pop("formulaPreservation")
        cases = [
            (
                "exit-mismatch",
                {
                    "passed": True,
                    "checks": _verification_checks(),
                    "failures": [],
                    "warnings": [],
                },
                1,
                "excel_expense_verify_exit_mismatch",
                "degraded",
            ),
            (
                "missing-check",
                {
                    "passed": True,
                    "checks": missing,
                    "failures": [],
                    "warnings": [],
                },
                0,
                "excel_verification_incomplete",
                "attention_required",
            ),
        ]
        for label, report, exit_code, failure_type, status in cases:
            with self.subTest(label=label), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                fx = self._subject_fixture(root)
                fx["delivery"].mkdir()
                fx["out"].write_bytes(b"old-delivery")
                inputs_before = _snapshot(
                    (fx["template"], fx["data"], fx["profile"])
                )
                old_sha = _sha256(fx["out"])
                delivery_before = _tree_snapshot(fx["delivery"])
                tools = _write_fake_tools(root, report, exit_code)
                patch_process, patch_powershell = _expense_patches()
                with patch(
                    "workpaper_quickfill.subjects.identify",
                    return_value=("abcdef123456", fx["layout"]),
                ), patch_process, patch_powershell:
                    result = fill_expense(
                        template=fx["template"], data=fx["data"], out=fx["out"],
                        profile=fx["profile"], overwrite=True, verifier=tools,
                    )
                self.assertFalse(result["passed"])
                self.assertEqual(result["exitCode"], 1)
                self.assertIn(
                    failure_type, {f["type"] for f in result["failures"]}
                )
                assessment = _assert_assessment(
                    self, result, phase="complete", status=status,
                    tied=False, consistent=True,
                )
                self.assertIn(
                    "verify.effective",
                    {item["id"] for item in assessment["exceptions"]},
                )
                _assert_delivery_unchanged(
                    self, delivery_before, fx["delivery"], fx["out"], old_sha
                )
                _assert_inputs_unchanged(self, inputs_before)

    def test_s4_subject_existing_placeholder_requires_explicit_acceptance(self):
        report = {
            "passed": False,
            "checks": _verification_checks(
                placeholders={"checked": True, "passed": False, "hitCount": 1}
            ),
            "failures": [
                {"type": "placeholder_residual", "location": "明细表!D5"}
            ],
            "warnings": [],
        }

        # Closed: the unchanged placeholder blocks installation.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = self._subject_fixture(root, placeholder=True)
            fx["delivery"].mkdir()
            fx["out"].write_bytes(b"old-delivery")
            inputs_before = _snapshot(
                (fx["template"], fx["data"], fx["profile"])
            )
            old_sha = _sha256(fx["out"])
            delivery_before = _tree_snapshot(fx["delivery"])
            tools = _write_fake_tools(root, report, 1)
            patch_process, patch_powershell = _expense_patches()
            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=("abcdef123456", fx["layout"]),
            ), patch_process, patch_powershell:
                result = fill_expense(
                    template=fx["template"], data=fx["data"], out=fx["out"],
                    profile=fx["profile"], overwrite=True, verifier=tools,
                )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 1)
            self.assertIn(
                "excel_verification_failed",
                {f["type"] for f in result["failures"]},
            )
            assessment = _assert_assessment(
                self, result, phase="complete", status="attention_required",
                tied=False, consistent=True,
            )
            exceptions = {item["id"]: item for item in assessment["exceptions"]}
            self.assertIn("verify.placeholders", exceptions)
            self.assertIs(exceptions["verify.placeholders"]["accepted"], False)
            self.assertNotIn("acceptedBy", exceptions["verify.placeholders"])
            _assert_delivery_unchanged(
                self, delivery_before, fx["delivery"], fx["out"], old_sha
            )
            _assert_inputs_unchanged(self, inputs_before)

        # Open: explicit acceptance still records the exception in assessment.
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fx = self._subject_fixture(root, placeholder=True)
            config = json.loads(fx["profile"].read_text("utf-8"))
            config["verify"] = {"allowExistingPlaceholders": True}
            fx["profile"].write_text(
                json.dumps(config, ensure_ascii=False), encoding="utf-8"
            )
            fx["delivery"].mkdir()
            fx["out"].write_bytes(b"old-delivery")
            inputs_before = _snapshot(
                (fx["template"], fx["data"], fx["profile"])
            )
            old_sha = _sha256(fx["out"])
            tools = _write_fake_tools(root, report, 1)
            patch_process, patch_powershell = _expense_patches()
            with patch(
                "workpaper_quickfill.subjects.identify",
                return_value=("abcdef123456", fx["layout"]),
            ), patch_process, patch_powershell:
                result = fill_expense(
                    template=fx["template"], data=fx["data"], out=fx["out"],
                    profile=fx["profile"], overwrite=True, verifier=tools,
                )
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            assessment = _assert_assessment(
                self, result, phase="complete", status="clean", tied=True,
                consistent=True,
            )
            exceptions = {item["id"]: item for item in assessment["exceptions"]}
            self.assertIn("verify.placeholders", exceptions)
            self.assertEqual(
                exceptions["verify.placeholders"].get("acceptedBy"),
                "verify.allowExistingPlaceholders",
            )
            self.assertEqual(
                result["verificationEffective"]["unchangedPlaceholderCount"], 1
            )
            self.assertFalse(result["verification"]["passed"])
            self.assertTrue(result["verificationEffective"]["passed"])
            self.assertNotEqual(_sha256(fx["out"]), old_sha)
            self.assertEqual(
                load_workbook(fx["out"])["明细表"]["D5"].value, "请填写"
            )
            _assert_inputs_unchanged(self, inputs_before)


if __name__ == "__main__":
    unittest.main(verbosity=2)
