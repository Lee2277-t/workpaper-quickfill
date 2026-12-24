"""Unit tests for the surgical multi-kind template repair engine and alias registry."""

from __future__ import annotations

import hashlib
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from workpaper_quickfill.errors import _FillError
from workpaper_quickfill.template_repair import CellFormulaPatch, repair_template_copy
from workpaper_quickfill import subjects


class TemplateRepairTests(unittest.TestCase):
    def _make_workbook(self, path: Path) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "审定表"
        ws["A1"] = "项目"
        ws["B1"] = "金额"
        ws["A2"] = "行1"
        ws["B2"] = 100
        ws["A3"] = "行2"
        ws["B3"] = 200
        ws["A4"] = "合计"
        ws["B4"] = "=SUM(B2:B2)"                  # truncated sum
        ws["C2"] = '=IF(B2>0,“有”,“无”)'           # curly quotes
        ws["D2"] = "=目录!#REF!"                   # broken ref
        ws["A6"] = "四、期末余额"
        ws["C6"] = "=C5+#REF!-#REF!"              # merged slave ghost formula
        ws["D6"] = "=B2+B3"                       # healthy sibling formula
        wb.create_sheet("目录")["D10"] = "EX3-4"
        wb.save(path)
        # Inject A6:C6 merge into XML after save to mirror real Excel merged-slave ghost formulas.
        import zipfile
        with zipfile.ZipFile(path, "r") as zin:
            items = [(info, zin.read(info.filename)) for info in zin.infolist()]
        with zipfile.ZipFile(path, "w") as zout:
            for info, data in items:
                if info.filename == "xl/worksheets/sheet1.xml":
                    data = data.replace(
                        b"</sheetData>",
                        b'</sheetData><mergeCells count="1"><mergeCell ref="A6:C6"/></mergeCells>',
                    )
                zout.writestr(info, data)
            zout.writestr(
                "xl/calcChain.xml",
                b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                b'<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                b'<c r="C6" i="1"/><c r="D6"/></calcChain>',
            )

    def test_surgical_replace_remove_and_curly_quote_preserves_merges_and_formulas(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src = root / "orig.xlsx"
            dst = root / "repaired.xlsx"
            self._make_workbook(src)
            orig_bytes = src.read_bytes()

            res = repair_template_copy(
                template=src,
                out=dst,
                patches=[
                    CellFormulaPatch("审定表", "B4", "replace_formula", "sum_range", "=SUM(B2:B2)", "=SUM(B2:B3)"),
                    CellFormulaPatch("审定表", "D2", "replace_formula", "broken_ref", "=目录!#REF!", "=目录!$D$10"),
                    CellFormulaPatch("审定表", "C6", "remove_formula", "ghost_formula", "=C5+#REF!-#REF!"),
                ],
                include_curly_quotes=True,
            )
            self.assertTrue(res["passed"])
            self.assertTrue(res["changed"])
            self.assertEqual(src.read_bytes(), orig_bytes)
            self.assertEqual(res["patchCount"], 4)
            self.assertEqual(res["removedFormulaLocations"], ["审定表!C6"])
            self.assertEqual(set(res["repairKinds"]), {"broken_ref", "curly_quote", "ghost_formula", "sum_range"})

            wb = load_workbook(dst, data_only=False)
            try:
                ws = wb["审定表"]
                self.assertEqual(ws["B4"].value, "=SUM(B2:B3)")
                self.assertEqual(ws["C2"].value, '=IF(B2>0,"有","无")')
                self.assertEqual(ws["D2"].value, "=目录!$D$10")
                self.assertIsNone(ws["C6"].value)
                self.assertEqual(ws["D6"].value, "=B2+B3")
                self.assertIn("A6:C6", {str(r) for r in ws.merged_cells.ranges})
            finally:
                wb.close()

    def test_rejects_mismatched_before_formula_and_remaining_ref(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src = root / "orig.xlsx"
            dst = root / "out.xlsx"
            self._make_workbook(src)

            with self.assertRaises(_FillError) as caught:
                repair_template_copy(
                    template=src, out=dst,
                    patches=[CellFormulaPatch("审定表", "B4", "replace_formula", "sum_range", "=SUM(B1:B2)", "=SUM(B2:B3)")],
                    include_curly_quotes=False,
                )
            self.assertEqual(caught.exception.failure_type, "template_repair_before_mismatch")
            self.assertFalse(dst.exists())

            with self.assertRaises(_FillError) as caught2:
                repair_template_copy(
                    template=src, out=dst,
                    patches=[CellFormulaPatch("审定表", "D2", "replace_formula", "broken_ref", "=目录!#REF!", "=目录!#REF!+1")],
                    include_curly_quotes=False,
                )
            self.assertEqual(caught2.exception.failure_type, "template_repair_invalid")
            self.assertFalse(dst.exists())

    def test_subjects_resolves_repaired_template_aliases_without_touching_quote_aliases(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            orig_key = next(iter(subjects.catalog().keys()))
            fake_copy = root / "repaired_copy.xlsx"
            fake_copy.write_bytes(b"synthetic-repaired-copy-bytes")
            digest = hashlib.sha256(fake_copy.read_bytes()).hexdigest()

            manifest = root / "repaired_template_aliases.json"
            manifest.write_text(json.dumps({
                "schemaVersion": 1,
                "aliases": {
                    digest: {
                        "originalSha256": orig_key,
                        "originalTemplateId": orig_key[:12],
                        "repairKinds": ["broken_ref"],
                        "repairedFormulaLocations": ["分析表!J2"],
                        "removedFormulaLocations": [],
                    }
                },
            }), encoding="utf-8")

            with patch.object(subjects, "_repaired_template_aliases_path", return_value=manifest):
                subjects._REPAIRED_TEMPLATE_ALIASES_CACHE.clear()
                resolved_key, is_rep, actual = subjects._classify_template_digest(digest)
                self.assertEqual(resolved_key, orig_key)
                self.assertTrue(is_rep)
                self.assertEqual(actual, digest)


if __name__ == "__main__":
    unittest.main(verbosity=2)
