from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook

from workpaper_quickfill.docx_scan import scan_docx
from workpaper_quickfill.word_fill import _load_core, fill_word, resolve_word_engine


def _make_word_template(path: Path) -> None:
    doc = Document()
    doc.add_paragraph("客户：示例公司")
    doc.add_paragraph("金额：1,000.00")
    doc.save(path)


def _make_list_workbook(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "清单"
    ws.append(["名称", "金额"])
    ws.append(["甲公司", 100])
    ws.append(["乙公司", 200])
    ws.append(["丙公司", 300])
    ws.row_dimensions[4].hidden = True
    wb.save(path)


def _make_profile(path: Path) -> None:
    profile = {
        "version": 2,
        "options": {
            "sheet_name": "清单",
            "header_row": 1,
            "detect_mode": "manual",
            "sample_row_number": None,
            "filename_pattern": "{名称}",
            "group_by_column": "",
            "merge_group_columns": [],
            "skip_hidden_rows": True,
            "remove_highlights": True,
            "export_merged_print_docx": True,
            "export_pdf": False,
            "export_ledger": False,
        },
        "mappings": [],
        "text_rules": [
            {
                "find_text": "示例公司",
                "column": "名称",
                "fmt": "text",
                "prefix": "",
                "suffix": "",
                "enabled": True,
                "source": "manual",
                "match_count": 1,
            },
            {
                "find_text": "1,000.00",
                "column": "金额",
                "fmt": "number_2",
                "prefix": "",
                "suffix": "",
                "enabled": True,
                "source": "manual",
                "match_count": 1,
            },
        ],
    }
    path.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")


class WordFillTests(unittest.TestCase):
    def _fixture(self, root: Path) -> tuple[Path, Path, Path, Path]:
        template = root / "template.docx"
        data = root / "list.xlsx"
        profile = root / "profile.json"
        out = root / "out"
        _make_word_template(template)
        _make_list_workbook(data)
        _make_profile(profile)
        return template, data, profile, out

    def test_wrong_count_missing_column_value_and_ambiguous_rules_stop_before_fill(self) -> None:
        for case in ("count", "blank", "duplicate", "error", "merge"):
            with self.subTest(case=case), tempfile.TemporaryDirectory() as tmp:
                template, data, profile, out = self._fixture(Path(tmp))
                cfg = json.loads(profile.read_text("utf-8"))
                if case in ("blank", "error"):
                    wb = Workbook()
                    wb.active.title = "清单"
                    wb.active.append(["名称", "金额"])
                    wb.active.append(["甲公司", None if case == "blank" else "#DIV/0!"])
                    wb.save(data)
                elif case == "duplicate":
                    cfg["text_rules"][1]["find_text"] = "示例公司"
                elif case == "merge":
                    cfg["options"]["merge_group_columns"] = ["不存在"]
                profile.write_text(json.dumps(cfg), encoding="utf-8")
                result = fill_word(template=template, data=data, out_dir=out, profile=profile,
                                   expected_count=3 if case == "count" else None, dry_run=True)
                self.assertEqual(result["exitCode"], 2, case)
                self.assertFalse(out.exists())

    def test_corrupted_amount_fails_even_if_counts_and_names_match(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            template, data, profile, out = self._fixture(Path(tmp))
            core = _load_core(resolve_word_engine())
            generate = core.batch_generate

            def corrupt(config):
                result = generate(config)
                path = result.items[0].output_path
                doc = Document(path)
                doc.paragraphs[1].text = "金额：1100.00"
                doc.save(path)
                return result

            with patch.object(core, "batch_generate", corrupt):
                result = fill_word(template=template, data=data, profile=profile, out_dir=out)
            self.assertEqual(result["exitCode"], 1)
            self.assertIn("word_source_mismatch", {f["type"] for f in result["failures"]})
            self.assertFalse(list(out.glob("*.docx")))

    def test_merge_requires_detail_rows_and_checks_both_amounts(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            template, data, profile, out = self._fixture(Path(tmp))
            wb = Workbook()
            wb.active.title = "清单"
            wb.active.append(["名称", "金额"])
            wb.active.append(["甲公司", 100])
            wb.active.append(["甲公司", 200])
            wb.save(data)
            args = dict(template=template, data=data, profile=profile, out_dir=out, merge_by=["名称"])
            rejected = fill_word(**args)
            self.assertEqual(rejected["failures"][0]["type"], "word_hit_mismatch")
            doc = Document()
            table = doc.add_table(rows=2, cols=2)
            table.cell(1, 0).text = "示例公司"
            table.cell(1, 1).text = "1,000.00"
            doc.save(template)
            result = fill_word(**args)
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["fill"]["docxCount"], 1)
            rows = Document(out / "甲公司.docx").tables[0].rows
            self.assertEqual([r.cells[1].text for r in rows[1:]], ["100.00", "200.00"])

    def test_reordered_highlights_invalidate_profile(self) -> None:
        from docx.enum.text import WD_COLOR_INDEX

        with tempfile.TemporaryDirectory() as tmp:
            template, data, profile, out = self._fixture(Path(tmp))
            doc = Document()
            for text in ["原金额", "原名称"]:
                doc.add_paragraph().add_run(text).font.highlight_color = WD_COLOR_INDEX.YELLOW
            doc.save(template)
            cfg = json.loads(profile.read_text("utf-8"))
            cfg["text_rules"] = []
            cfg["mappings"] = [
                {"slot_id": 0, "column": "名称", "original_text": "原名称"},
                {"slot_id": 1, "column": "金额", "original_text": "原金额"},
            ]
            profile.write_text(json.dumps(cfg), encoding="utf-8")
            result = fill_word(template=template, data=data, profile=profile, out_dir=out)
            self.assertEqual(result["exitCode"], 2)
            self.assertFalse(out.exists())
            cfg["mappings"][0].update(column="金额", original_text="原金额")
            cfg["mappings"][1].update(column="名称", original_text="原名称")
            profile.write_text(json.dumps(cfg), encoding="utf-8")
            result = fill_word(template=template, data=data, profile=profile, out_dir=out)
            self.assertTrue(result["passed"], result["failures"])

    def test_fill_word_profile_defaults_to_visible_rows_and_verifies(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, out = self._fixture(root)
            before_template = template.read_bytes()
            before_data = data.read_bytes()
            result = fill_word(
                template=template,
                data=data,
                out_dir=out,
                profile=profile,
                forbidden_terms=["示例公司"],
                stale_years=[2024],
            )
            self.assertTrue(result["passed"], msg=result.get("failures"))
            self.assertEqual(result["exitCode"], 0)
            self.assertEqual(result["fill"]["docxCount"], 2)
            self.assertEqual(len(result["fill"]["helperFiles"]), 1)
            self.assertTrue(Path(result["fill"]["helperFiles"][0]).is_file())
            self.assertEqual(
                result["inspection"]["selection"],
                {
                    "rowsTotal": 3,
                    "rowsVisible": 2,
                    "rowsHidden": 1,
                    "rowsSelected": 2,
                    "groups": 2,
                    "visibleOnly": True,
                    "sheet": "清单",
                },
            )
            self.assertEqual(result["verification"]["fileCount"], 2)
            self.assertTrue(result["verification"]["passed"])
            # The pre-existing template and source list were never modified.
            self.assertEqual(template.read_bytes(), before_template)
            self.assertEqual(data.read_bytes(), before_data)
            # Only the two visible rows became documents; the helper merged
            # print file is excluded from the verification count.
            docx_paths = [
                Path(item["path"]) for item in result["verification"]["files"]
            ]
            names = sorted(path.name for path in docx_paths)
            self.assertEqual(names, ["乙公司.docx", "甲公司.docx"])
            for path in docx_paths:
                scan = scan_docx(path, placeholder_patterns=[], stale_years=[])
                self.assertNotIn("示例公司", scan["flatText"])
                self.assertNotIn("丙公司", scan["flatText"])

    def test_fill_word_include_hidden_and_dry_run_save_profile(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, out = self._fixture(root)
            saved = root / "saved-effective.json"
            result = fill_word(
                template=template,
                data=data,
                out_dir=out,
                profile=profile,
                include_hidden=True,
                dry_run=True,
                save_profile=saved,
            )
            self.assertTrue(result["passed"], msg=result.get("failures"))
            self.assertTrue(result["dryRun"])
            self.assertEqual(result["inspection"]["selection"]["rowsTotal"], 3)
            self.assertEqual(result["inspection"]["selection"]["rowsSelected"], 3)
            self.assertFalse(out.exists())
            self.assertTrue(saved.is_file())
            saved_data = json.loads(saved.read_text(encoding="utf-8"))
            self.assertFalse(saved_data["options"]["skip_hidden_rows"])

    def test_fill_word_requires_explicit_profile_or_accept_detected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template, data, profile, out = self._fixture(root)
            result = fill_word(template=template, data=data, out_dir=out)
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertEqual(
                [item["type"] for item in result["failures"]],
                ["word_profile_required"],
            )
            self.assertFalse(out.exists())

    def test_fill_word_detected_sample_weak_anchor_is_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # This mirrors the real bank-confirmation template: it has no
            # highlights/placeholders and sample inference latches onto "0.00".
            template = root / "template.docx"
            data = root / "list.xlsx"
            out = root / "out"
            doc = Document()
            doc.add_paragraph("余额：125,000.00")
            doc.add_paragraph("差异：0.00")
            doc.save(template)
            wb = Workbook()
            ws = wb.active
            ws.title = "清单"
            ws.append(["名称", "差异"])
            ws.append(["甲公司", 12.34])
            ws.append(["乙公司", 0.0])
            wb.save(data)
            result = fill_word(
                template=template,
                data=data,
                out_dir=out,
                accept_detected=True,
                dry_run=True,
            )
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertIn(
                "word_weak_sample_anchors",
                {item["type"] for item in result["failures"]},
            )
            self.assertFalse(out.exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
