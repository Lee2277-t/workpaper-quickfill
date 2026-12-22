"""Rejected files must never reach the delivery directory."""

import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import test_excel_fill as cells
import test_word_fill as word
from _expense_fixture import build_hd_fixture
from test_expense_fill import _node_ready
from workpaper_quickfill.expense_fill import fill_expense
from workpaper_quickfill.runner import ProcessResult, run_process


def _run_without_com(command):
    if "fill-batch" not in command:
        return run_process(command)
    (job,) = json.loads(Path(command[-1]).read_text("utf-8"))["jobs"]
    wb = load_workbook(job["templatePath"])
    count = 0
    for task in job["sheets"]:
        for row in task["plan"]:
            for cell in row["cells"]:
                wb[task["sheet"]].cell(row["row"] + 1, cell["col"] + 1, cell["value"])
                count += 1
    wb.save(job["outputPath"])
    report = {"results": [{"ok": True, "writtenCells": count, "errorCount": 0}]}
    return ProcessResult(0, json.dumps(report), "", command)


class DeliveryTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.out = self.root / "delivery"
        self.out.mkdir()

    def test_word_bad_document_blocks_entire_batch_and_helpers(self):
        template, data, profile, _ = word.WordFillTests()._fixture(self.root)
        existing = self.out / "甲公司.docx"
        existing.write_bytes(b"approved")
        result = word.fill_word(
            template=template, data=data, profile=profile, out_dir=self.out,
            forbidden_terms=["乙公司"], overwrite=True,
        )
        self.assertEqual(result["exitCode"], 1, result["failures"])
        self.assertFalse(result["verification"]["passed"])
        self.assertEqual(existing.read_bytes(), b"approved")
        self.assertEqual(list(self.out.iterdir()), [existing])

    def _check_rejected_workbook(self, fill, **kwargs):
        target = self.out / "report.xlsx"
        for existing in (False, True):
            with self.subTest(existing=existing):
                if existing:
                    target.write_bytes(b"approved")
                result = fill(out=target, overwrite=existing, **kwargs)
                self.assertEqual(result["exitCode"], 1, result["failures"])
                self.assertFalse(result["verification"]["passed"])
                self.assertEqual(list(self.out.iterdir()), [target] if existing else [])
                if existing:
                    self.assertEqual(target.read_bytes(), b"approved")

    @unittest.skipUnless(cells._tools_available(), "需要 workpaper-verifier")
    def test_cells_rejected_workbook_is_not_installed(self):
        template, data, profile = cells.ExcelFillTests()._fixture(self.root)
        cells._make_source(data, rows=[["请填写", 100, "001"]])
        self._check_rejected_workbook(
            cells.fill_excel, template=template, data=data, profile=profile,
        )

    @unittest.skipUnless(_node_ready() and cells._tools_available(), "需要 Node 与审核工具")
    @patch("workpaper_quickfill.expense_fill._resolve_powershell", return_value="powershell")
    @patch("workpaper_quickfill.expense_fill.run_process", _run_without_com)
    def test_expense_rejected_workbook_is_not_installed(self, _powershell):
        fx = build_hd_fixture(self.root)
        self._check_rejected_workbook(
            fill_expense, template=fx["template"], data=fx["current"],
            profile=fx["profile"], toc_overrides=["company=请填写"],
        )
