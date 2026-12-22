"""Synthetic tests for the blank-copy recalculation report."""

import copy
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from scripts.blank_report import render_report


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "blank_report.py"


def sha(character):
    return character * 64


class BlankReportTests(unittest.TestCase):
    def test_summary_counts_sheets_errors_and_zero_copies(self):
        catalog = {
            sha("a"): {"code": "AA", "name": "甲模板.xlsx"},
            sha("b"): {"code": "AB", "name": "乙模板.xlsx"},
            sha("c"): {"code": "AC", "name": "零错模板.xlsx"},
            sha("d"): {"code": "AD", "name": "未复算模板.xlsx"},
        }
        errors = {
            sha("a"): {
                "表一 !C9": "#NAME?",
                "表一 !C10": "#NAME?",
                "表!二!D4": "#NAME?",
                "其他!B1": "#DIV/0!",
                "其他!B2": "#DIV/0!",
            },
            sha("b"): {"表一 !C9": "#NAME?"},
            sha("c"): {},
        }
        original = copy.deepcopy((errors, catalog))

        report = render_report(errors, catalog)

        self.assertEqual((errors, catalog), original)
        self.assertTrue(report.startswith("# 底稿模板空白副本重算错误诊断\n"))
        self.assertTrue(report.endswith("\n"))
        for text in (
            "总模板数：4",
            "已复算：3",
            "未复算：1（无结论，不算零错，不展示明细）",
            "零错模板数：1",
            "有错模板数：2",
            "错误格总数：6",
            "| `#NAME?` | 2 | 4 |",
            "| `#DIV/0!` | 1 | 2 |",
            "原版空白副本与实填底稿不同",
            "不能据此放行或交付",
            "严禁擅改公式或代填风险评级",
            "### `aaaaaaaaaaaa` AA 甲模板.xlsx",
            "### `bbbbbbbbbbbb` AB 乙模板.xlsx",
            "- 表名：「表一 」；错误类型：`#NAME?`；格数：2；"
            "地址：`表一 !C9`、`表一 !C10`",
            "- 表名：「表!二」；错误类型：`#NAME?`；格数：1；"
            "地址：`表!二!D4`",
            "- 表名：「其他」；错误类型：`#DIV/0!`；格数：2；"
            "地址：`其他!B1`、`其他!B2`",
            "`cccccccccccc` AC 零错模板.xlsx：已复算，0 个 Excel 错误。",
        ):
            self.assertIn(text, report)
        self.assertNotIn("未复算模板.xlsx", report)
        self.assertNotIn("`dddddddddddd`", report)

    def test_preserves_leading_and_trailing_sheet_spaces(self):
        report = render_report(
            {
                sha("a"): {
                    "表一 !C9": "#NAME?",
                    " 前导!B2": "#NAME?",
                    "表!二!D4": "#NAME?",
                }
            },
            {sha("a"): {"code": "AA", "name": "甲模板.xlsx"}},
        )

        self.assertIn("- 表名：「 前导」", report)
        self.assertIn("` 前导!B2`", report)
        self.assertIn("- 表名：「表一 」", report)
        self.assertIn("`表一 !C9`", report)
        self.assertIn("- 表名：「表!二」", report)
        self.assertIn("`表!二!D4`", report)
        self.assertNotIn("表名：「表一」", report)

    def test_versions_remain_separate(self):
        catalog = {
            sha("a"): {"code": "AA", "name": "同名模板.xlsx"},
            sha("b"): {"code": "AA", "name": "同名模板.xlsx"},
        }
        report = render_report(
            {
                sha("a"): {"甲表!A1": "#NAME?"},
                sha("b"): {"甲表!A2": "#DIV/0!"},
            },
            catalog,
        )

        self.assertIn("### `aaaaaaaaaaaa` AA 同名模板.xlsx", report)
        self.assertIn("### `bbbbbbbbbbbb` AA 同名模板.xlsx", report)
        self.assertIn("地址：`甲表!A1`", report)
        self.assertIn("地址：`甲表!A2`", report)
        self.assertEqual(report.count("### "), 2)

    def test_zero_errors_is_not_untested_or_a_release(self):
        catalog = {
            sha("a"): {"code": "AA", "name": "零错一.xlsx"},
            sha("b"): {"code": "AB", "name": "零错二.xlsx"},
        }
        report = render_report({sha("a"): {}, sha("b"): {}}, catalog)

        self.assertIn("已复算：2", report)
        self.assertIn("未复算：0（无结论，不算零错，不展示明细）", report)
        self.assertIn("零错模板数：2", report)
        self.assertIn("有错模板数：0", report)
        self.assertIn("错误格总数：0", report)
        self.assertIn("（无错误类型）", report)
        self.assertIn("## 零错模板", report)
        self.assertNotIn("## 有错模板\n\n无。\n\n###", report)
        self.assertIn("`aaaaaaaaaaaa` AA 零错一.xlsx：已复算，0 个 Excel 错误。", report)
        self.assertIn("`bbbbbbbbbbbb` AB 零错二.xlsx：已复算，0 个 Excel 错误。", report)
        self.assertIn("不能据此放行或交付", report)

    def test_rejects_unknown_template_and_empty_inputs(self):
        catalog = {sha("a"): {"code": "AA", "name": "甲模板.xlsx"}}
        errors = {sha("a"): {"甲表!A1": "#NAME?"}}

        for bad_errors, bad_catalog in (
            ({}, catalog),
            (errors, {}),
            ({sha("f"): {"甲表!A1": "#NAME?"}}, catalog),
            (None, catalog),
            (errors, None),
        ):
            with self.subTest(errors=bad_errors, catalog=bad_catalog):
                with self.assertRaises(ValueError):
                    render_report(bad_errors, bad_catalog)


class BlankReportCliTests(unittest.TestCase):
    def test_cli_reads_repo_relative_inputs_and_prints_utf8(self):
        catalog = {
            sha("a"): {"code": "AA", "name": "甲模板.xlsx"},
            sha("b"): {"code": "AB", "name": "零错模板.xlsx"},
        }
        errors = {
            sha("a"): {"表一 !C9": "#NAME?"},
            sha("b"): {},
        }
        with tempfile.TemporaryDirectory() as directory:
            repo = Path(directory)
            (repo / "scripts").mkdir()
            (repo / "workpaper_quickfill").mkdir()
            shutil.copyfile(SCRIPT, repo / "scripts" / "blank_report.py")
            (repo / "workpaper_quickfill" / "blank_errors.json").write_text(
                json.dumps(errors, ensure_ascii=False), encoding="utf-8"
            )
            (repo / "workpaper_quickfill" / "subject_layouts.json").write_text(
                json.dumps(catalog, ensure_ascii=False), encoding="utf-8"
            )
            before = sorted(
                str(path.relative_to(repo)).replace("\\", "/")
                for path in repo.rglob("*")
            )
            result = subprocess.run(
                [
                    sys.executable,
                    "-B",
                    str(repo / "scripts" / "blank_report.py"),
                ],
                cwd=repo,
                capture_output=True,
                check=False,
            )
            after = sorted(
                str(path.relative_to(repo)).replace("\\", "/")
                for path in repo.rglob("*")
            )
        self.assertEqual(after, before)
        self.assertEqual(result.returncode, 0, result.stderr.decode("utf-8"))
        self.assertEqual(result.stdout.decode("utf-8"), render_report(errors, catalog))
        self.assertEqual(result.stderr, b"")


if __name__ == "__main__":
    unittest.main()
