from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from docx import Document
from openpyxl import Workbook, load_workbook

from workpaper_quickfill.word_fill import fill_word

from test_word_fill import _make_profile, _make_word_template


class ZeroWordFillTests(unittest.TestCase):
    def _fixture(
        self, root: Path, rows: list[list[object]], *, table: bool = False
    ) -> tuple[Path, Path, Path, Path]:
        template = root / "template.docx"
        data = root / "list.xlsx"
        profile = root / "profile.json"
        out = root / "out"
        if table:
            doc = Document()
            tbl = doc.add_table(rows=2, cols=2)
            tbl.cell(1, 0).text = "示例公司"
            tbl.cell(1, 1).text = "1,000.00"
            doc.save(template)
        else:
            _make_word_template(template)
        wb = Workbook()
        ws = wb.active
        ws.title = "清单"
        ws.append(["名称", "金额"])
        for row in rows:
            ws.append(row)
        wb.save(data)
        _make_profile(profile)
        cfg = json.loads(profile.read_text(encoding="utf-8"))
        cfg["text_rules"][1]["prefix"] = "¥"
        cfg["text_rules"][1]["suffix"] = "元"
        profile.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        return template, data, profile, out

    def test_text_replacement_blanks_zero_amounts_and_keeps_non_amount_zero(self) -> None:
        rows = [
            ["0", 0],
            ["零点零", "0.00"],
            ["负零", "-0.00"],
            ["非零", 123.45],
        ]
        with tempfile.TemporaryDirectory() as tmp:
            template, data, profile, out = self._fixture(Path(tmp), rows)
            result = fill_word(template=template, data=data, profile=profile, out_dir=out)
            self.assertTrue(result["passed"], result.get("failures"))
            expected = {
                "0.docx": ["客户：0", "金额："],
                "零点零.docx": ["客户：零点零", "金额："],
                "负零.docx": ["客户：负零", "金额："],
                "非零.docx": ["客户：非零", "金额：¥123.45元"],
            }
            for name, want in expected.items():
                paras = [p.text for p in Document(out / name).paragraphs]
                self.assertEqual(paras, want, name)

    def test_highlights_blank_zero_money_but_keep_zero_quantity(self):
        from docx.enum.text import WD_COLOR_INDEX

        with tempfile.TemporaryDirectory() as tmp:
            template, data, profile, out = self._fixture(Path(tmp), [["甲", 0]])
            wb = load_workbook(data)
            wb.active["C1"], wb.active["C2"] = "数量", 0
            wb.save(data)
            wb.close()
            doc = Document()
            fields = [("金额", "rmb_upper"), ("数量", "number_2")]
            for col, _ in fields:
                doc.add_paragraph(col + "：").add_run("原" + col).font.highlight_color = WD_COLOR_INDEX.YELLOW
            doc.save(template)
            cfg = json.loads(profile.read_text("utf8"))
            cfg["text_rules"] = []
            cfg["mappings"] = [
                dict(slot_id=i, column=col, fmt=fmt, original_text="原" + col)
                for i, (col, fmt) in enumerate(fields)
            ]
            profile.write_text(json.dumps(cfg), "utf8")
            result = fill_word(template=template, data=data, profile=profile, out_dir=out)
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual([p.text for p in Document(out / "甲.docx").paragraphs], ["金额：", "数量：0.00"])

    def test_merge_table_detail_rows_blank_zero_amounts(self) -> None:
        rows = [
            ["甲公司", 0],
            ["甲公司", "0.00"],
            ["甲公司", "-0.00"],
            ["甲公司", 250],
        ]
        with tempfile.TemporaryDirectory() as tmp:
            template, data, profile, out = self._fixture(Path(tmp), rows, table=True)
            result = fill_word(
                template=template,
                data=data,
                profile=profile,
                out_dir=out,
                merge_by=["名称"],
            )
            self.assertTrue(result["passed"], result.get("failures"))
            tbl_rows = Document(out / "甲公司.docx").tables[0].rows
            self.assertEqual([r.cells[1].text for r in tbl_rows[1:]], ["", "", "", "¥250.00元"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
