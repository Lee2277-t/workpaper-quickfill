from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from workpaper_quickfill.batch_fill import fill_excel_batch
from workpaper_quickfill.excel_fill import _plan_cells, fill_excel
from workpaper_quickfill.errors import _FillError

from test_excel_fill import _make_profile, _make_source, _make_template, _tools_available


class ZeroCellsTests(unittest.TestCase):
    def test_zero_amount_skipped_and_non_amount_preserved(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile_path = root / "t.xlsx", root / "d.xlsx", root / "p.json"
            _make_template(template)
            _make_source(
                data,
                headers=["名称", "金额", "文本", "数量", "比例"],
                rows=[
                    ["甲", 0, "000", 0, 0],
                    ["乙", "0.00", "001", 2, 0.5],
                    ["丙", -0.0, "002", 3, 1.0],
                    ["丁", 123.45, "003", 4, 0.25],
                ],
            )
            _make_profile(profile_path)
            profile = json.loads(profile_path.read_text(encoding="utf-8"))
            profile["fixed"] = [
                {"sheet": "封面", "cell": "B3", "source": "源!B2"},
                {"sheet": "封面", "cell": "B6", "value": 0, "type": "amount"},
                {"sheet": "封面", "cell": "B7", "value": 88.5, "type": "amount"},
                {"sheet": "封面", "cell": "B2", "value": "一次"},
            ]
            profile["rows"] = [
                {
                    "sheet": "明细",
                    "firstDataRow": 2,
                    "lastDataRow": 5,
                    "columns": {"name": "名称", "amt": "金额", "code": "文本", "qty": "数量", "rate": "比例"},
                    "map": [
                        {"target": "A", "from": "name", "type": "text"},
                        {"target": "B", "from": "amt", "type": "number"},
                        {"target": "C", "from": "code", "type": "text"},
                        {"target": "D", "from": "qty", "type": "number"},
                        {"target": "E", "from": "rate", "type": "number"},
                        {"target": "F", "from": "amt", "type": "auto"},
                    ],
                }
            ]

            plan = _plan_cells(
                template_path=template, data_path=data, profile=profile, profile_dir=root
            )
            ops = plan["ops"]
            self.assertEqual(plan["cellCount"], sum(len(v) for v in ops.values()))

            cover_cells = [item["cell"] for item in ops["封面"]]
            self.assertEqual(cover_cells.count("B2"), 1)
            self.assertIn("B7", cover_cells)
            self.assertEqual(plan["skippedZeroAmounts"], 8)
            for skipped in ("B3", "B6"):
                self.assertNotIn(skipped, cover_cells)

            detail = {(item["cell"], item["value"]) for item in ops["明细"]}
            detail_cells = {item["cell"] for item in ops["明细"]}
            for col in ("B", "F"):
                for row in (2, 3, 4):
                    self.assertNotIn(f"{col}{row}", detail_cells)
            self.assertIn(("B5", 123.45), detail)
            self.assertIn(("F5", 123.45), detail)
            self.assertIn(("C2", "000"), detail)
            self.assertIn(("D2", 0), detail)
            self.assertIn(("E2", 0), detail)

    def test_fixed_zero_uses_column_title_before_neighboring_data(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data = root / "t.xlsx", root / "d.xlsx"
            _make_template(template)
            _make_source(data)
            book = load_workbook(template)
            ws = book["明细"]
            ws["A2"], ws["B1"] = "销售费用", "数量"
            ws["C1"], ws["E2"] = "费用编码", "期末金额"
            ws["G1"], ws["H1"] = "净值", "折旧年限"
            book.save(template)
            book.close()
            profile = {"fixed": [
                {"sheet": "明细", "cell": cell, "value": 0}
                for cell in ("B2", "C2", "F2", "G2", "H2")
            ]}
            plan = _plan_cells(template_path=template, data_path=data, profile=profile, profile_dir=root)
            self.assertEqual([item["cell"] for item in plan["ops"]["明细"]], ["B2", "C2", "H2"])

    def test_zero_does_not_hide_conflicts(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data = root / "t.xlsx", root / "d.xlsx"
            _make_template(template)
            _make_source(data)
            zero = {"sheet": "封面", "cell": "A3", "value": 0, "type": "amount"}
            for rules, error in (([zero, dict(zero, value=5)], "excel_duplicate_target"),
                                 ([dict(zero, cell="B4", previous="旧值")], "excel_target_not_empty"),
                                 ([dict(zero, cell="C2")], "excel_target_formula"),
                                 ([dict(zero, cell="D2")], "excel_target_merged")):
                with self.assertRaises(_FillError) as caught:
                    _plan_cells(template_path=template, data_path=data,
                                profile={"fixed": rules}, profile_dir=root)
                self.assertEqual(caught.exception.failure_type, error)

    def test_all_zero_amount_is_a_valid_empty_plan(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile = root / "t.xlsx", root / "d.xlsx", root / "p.json"
            _make_template(template)
            _make_source(data)
            profile.write_text(json.dumps({"kind": "cells", "fixed": [
                {"sheet": "明细", "cell": "B2", "value": 0},
            ]}), "utf8")
            result = fill_excel(template=template, data=data, profile=profile,
                                out=root / "out.xlsx", dry_run=True)
            self.assertTrue(result["passed"], result)
            self.assertEqual(result["fill"]["plannedCells"], 0)
            self.assertEqual(result["plan"]["skippedZeroAmounts"], 1)


    def test_zero_only_and_mixed_batch_readback(self):
        if not _tools_available():
            self.skipTest("Excel 写入和审核工具不可用")
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data = root / "t.xlsx", root / "d.xlsx"
            _make_template(template)
            _make_source(data)
            original = template.read_bytes()
            jobs = []
            for i, values in enumerate(({"B2": 0}, {"B2": 0, "B3": 12.34, "A3": "000"})):
                profile = root / f"p{i}.json"
                fixed = [{"sheet": "明细", "cell": k, "value": v} for k, v in values.items()]
                profile.write_text(json.dumps({"kind": "cells", "fixed": fixed}), "utf8")
                jobs.append(dict(template=template, data=data, profile=profile, out=root / f"o{i}.xlsx"))
            result = fill_excel_batch(jobs)
            self.assertTrue(result["passed"], result)
            self.assertEqual([r["fill"]["writtenCells"] for r in result["results"]], [0, 2])
            for i, job in enumerate(jobs):
                book = load_workbook(job["out"])
                self.assertIsNone(book["明细"]["B2"].value)
                self.assertEqual(book["封面"]["C2"].value, "=1+1")
                if i:
                    self.assertEqual(book["明细"]["B3"].value, 12.34)
                    self.assertEqual(book["明细"]["A3"].value, "000")
                book.close()
            self.assertEqual(template.read_bytes(), original)


if __name__ == "__main__":
    unittest.main()
