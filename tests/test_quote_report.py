"""Synthetic tests for the read-only curly-quote diagnostic report."""

import copy
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from scripts.quote_report import render_report


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "quote_report.py"


def make_row(
    template_id="0123456789ab",
    name="模拟模板.xlsx",
    locations=None,
    errors=None,
):
    locations = ["模拟表!E30"] if locations is None else list(locations)
    if errors is None:
        errors = {location: "#NAME?" for location in locations}
    return {
        "templateId": template_id,
        "name": name,
        "locations": locations,
        "errors": dict(errors),
    }


class QuoteReportTests(unittest.TestCase):
    def test_complete_evidence_renders_summary_and_table(self):
        rows = [
            make_row(locations=["甲表!E30", "甲表!F3"]),
            make_row(
                template_id="abcdef012345",
                name="乙模板.xlsx",
                locations=["乙表!D5"],
            ),
        ]
        original = copy.deepcopy(rows)

        report = render_report(rows)

        self.assertEqual(rows, original)
        self.assertTrue(report.startswith("# 底稿模板引号缺陷只读诊断报告\n"))
        for text in (
            "仅限空白副本诊断",
            "不能据此放行或交付",
            "不得擅改风险评级或模板",
            "| 版本 | 名称 | 原目标位置 | 复现的目标格数 | 未匹配 | 额外错误 | 诊断结论 |",
        ):
            self.assertIn(text, report)
        self.assertIn("- 模板数：2", report)
        self.assertIn("- 目标总数：3", report)
        self.assertIn("- 命中格数：3", report)
        self.assertIn("- 完全吻合模板数：2", report)
        self.assertIn(
            "| 0123456789ab | 模拟模板.xlsx | 甲表!E30<br>甲表!F3 | 2 | — | — | 完全吻合 |",
            report,
        )
        self.assertIn(
            "| abcdef012345 | 乙模板.xlsx | 乙表!D5 | 1 | — | — | 完全吻合 |",
            report,
        )
        self.assertTrue(report.endswith("\n"))

    def test_same_error_count_in_wrong_cells_is_not_complete(self):
        row = make_row(
            locations=["甲表!E30", "甲表!F3"],
            errors={"甲表!F3": "#NAME?", "甲表!G4": "#NAME?"},
        )

        report = render_report([row])

        self.assertIn("- 目标总数：2", report)
        self.assertIn("- 命中格数：1", report)
        self.assertIn("- 完全吻合模板数：0", report)
        self.assertIn("甲表!E30（期望 #NAME?，未报错）", report)
        self.assertIn("甲表!G4（#NAME?）", report)
        self.assertIn("不完全吻合（部分目标未复现）", report)

    def test_same_address_different_error_type_is_not_complete(self):
        row = make_row(
            locations=["甲表!E30"],
            errors={"甲表!E30": "#DIV/0!"},
        )

        report = render_report([row])

        self.assertIn("- 命中格数：0", report)
        self.assertIn("- 完全吻合模板数：0", report)
        self.assertIn(
            "甲表!E30（期望 #NAME?，实际 #DIV/0!）", report
        )
        self.assertIn("不完全吻合（未复现任何目标错误）", report)
        self.assertNotIn("| 甲表!E30 | — | — | 完全吻合 |", report)

    def test_extra_error_prevents_complete_match(self):
        row = make_row(
            locations=["甲表!E30"],
            errors={"甲表!E30": "#NAME?", "甲表!F3": "#VALUE!"},
        )

        report = render_report([row])

        self.assertIn("- 命中格数：1", report)
        self.assertIn("- 完全吻合模板数：0", report)
        self.assertIn("甲表!F3（#VALUE!）", report)
        self.assertIn("不完全吻合（目标格均命中，但有额外错误）", report)

    def test_missing_target_error_prevents_complete_match(self):
        row = make_row(
            locations=["甲表!E30", "甲表!F3"],
            errors={"甲表!E30": "#NAME?"},
        )

        report = render_report([row])

        self.assertIn("- 命中格数：1", report)
        self.assertIn("- 完全吻合模板数：0", report)
        self.assertIn("甲表!F3（期望 #NAME?，未报错）", report)
        self.assertIn("不完全吻合（部分目标未复现）", report)

    def test_empty_errors_are_valid_negative_evidence(self):
        row = make_row(locations=["甲表!E30"], errors={})

        report = render_report([row])

        self.assertIn("- 目标总数：1", report)
        self.assertIn("- 命中格数：0", report)
        self.assertIn("- 完全吻合模板数：0", report)
        self.assertIn("甲表!E30（期望 #NAME?，未报错）", report)

    def assert_invalid(self, rows):
        with self.assertRaises(ValueError):
            render_report(rows)

    def test_rejects_empty_and_non_list_rows(self):
        for bad in ([], None, {}, "input", (make_row(),)):
            with self.subTest(rows=bad):
                self.assert_invalid(bad)

    def test_rejects_bad_row_shape_and_missing_fields(self):
        for bad in (None, [], "row", 1):
            with self.subTest(row=bad):
                self.assert_invalid([bad])
        for field in ("templateId", "name", "locations", "errors"):
            with self.subTest(missing=field):
                row = make_row()
                del row[field]
                self.assert_invalid([row])
        row = make_row()
        row["unexpected"] = "ambiguous"
        self.assert_invalid([row])

    def test_rejects_invalid_and_duplicate_template_ids(self):
        for bad in (
            "ABCDEF012345",
            "0123456789a",
            "0123456789abc",
            "0123456789ag",
            "",
            " 0123456789ab",
            123456789012,
            None,
        ):
            with self.subTest(template_id=bad):
                row = make_row()
                row["templateId"] = bad
                self.assert_invalid([row])

        self.assert_invalid([make_row(), make_row()])

    def test_rejects_invalid_names(self):
        for bad in ("", "  ", "模板.xlsx ", " 模板.xlsx", "模板\n.xlsx", "模板\t.xlsx", None, 1, []):
            with self.subTest(name=bad):
                row = make_row()
                row["name"] = bad
                self.assert_invalid([row])

    def test_rejects_empty_duplicate_and_invalid_locations(self):
        for bad_locations in ("甲表!E30", [], [None], [1], [""], ["  "]):
            with self.subTest(locations=bad_locations):
                row = make_row()
                row["locations"] = bad_locations
                self.assert_invalid([row])

        for locations in (
            ["甲表!E30", "甲表!E30"],
            ["甲表!E30", "甲表!$E$30"],
        ):
            with self.subTest(duplicate=locations):
                row = make_row()
                row["locations"] = locations
                self.assert_invalid([row])

        for bad in (
            "E30",
            "甲表!E0",
            "甲表!E",
            "甲表!30",
            "甲表!e30",
            "甲表!XFE1",
            "甲表!E1048577",
            "甲表!!E30",
            "!E30",
            "甲表! E30",
            " 甲表!E30",
            "甲表!E30 ",
            " !E30",
            "   !E30",
            1,
            None,
            "",
            "  ",
        ):
            with self.subTest(location=bad):
                row = make_row()
                row["locations"] = [bad]
                self.assert_invalid([row])

    def test_preserves_sheet_name_with_trailing_space(self):
        spaced = "甲表 !E30"
        report = render_report(
            [make_row(locations=[spaced], errors={spaced: "#NAME?"})]
        )
        self.assertIn("| 0123456789ab | 模拟模板.xlsx | 甲表 !E30 | 1 | — | — | 完全吻合 |", report)
        self.assertIn("- 命中格数：1", report)

        wrong_errors = render_report(
            [make_row(locations=[spaced], errors={"甲表!E30": "#NAME?"})]
        )
        self.assertIn(f"{spaced}（期望 #NAME?，未报错）", wrong_errors)
        self.assertIn("甲表!E30（#NAME?）", wrong_errors)
        self.assertNotIn("| 完全吻合 |", wrong_errors)

        wrong_locations = render_report(
            [make_row(locations=["甲表!E30"], errors={spaced: "#NAME?"})]
        )
        self.assertIn("甲表!E30（期望 #NAME?，未报错）", wrong_locations)
        self.assertIn(f"{spaced}（#NAME?）", wrong_locations)
        self.assertNotIn("| 完全吻合 |", wrong_locations)

    def test_rejects_invalid_errors_mapping(self):
        for bad in ([], None, "errors", 1):
            with self.subTest(errors=bad):
                row = make_row()
                row["errors"] = bad
                self.assert_invalid([row])

        for address in ("E30", "甲表!E0", "甲表!$E$30 ", 1, None):
            with self.subTest(address=address):
                row = make_row()
                row["errors"] = {address: "#NAME?"}
                self.assert_invalid([row])

        for error_type in (
            "",
            "#BOGUS!",
            "#name?",
            " #NAME?",
            "#NAME? ",
            None,
            1,
            True,
            ["#NAME?"],
        ):
            with self.subTest(error_type=error_type):
                row = make_row()
                row["errors"] = {"甲表!E30": error_type}
                self.assert_invalid([row])

        row = make_row()
        row["errors"] = {
            "甲表!E30": "#NAME?",
            "甲表!$E$30": "#NAME?",
        }
        self.assert_invalid([row])


class QuoteReportCliTests(unittest.TestCase):
    def test_cli_writes_report_to_stdout(self):
        rows = [make_row(locations=["甲表!E30", "甲表!F3"])]
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "input.json"
            path.write_text(json.dumps(rows, ensure_ascii=False), encoding="utf-8")
            result = subprocess.run(
                [sys.executable, "-B", str(SCRIPT), str(path)],
                cwd=ROOT,
                capture_output=True,
                check=False,
            )
        self.assertEqual(result.returncode, 0, result.stderr.decode("utf-8"))
        self.assertEqual(result.stdout.decode("utf-8"), render_report(rows))
        self.assertEqual(result.stderr, b"")

    def test_cli_rejects_invalid_evidence_without_report(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "empty.json"
            path.write_text("[]", encoding="utf-8")
            result = subprocess.run(
                [sys.executable, "-B", str(SCRIPT), str(path)],
                cwd=ROOT,
                capture_output=True,
                check=False,
            )
        self.assertEqual(result.returncode, 1)
        self.assertEqual(result.stdout, b"")
        self.assertIn("non-empty list", result.stderr.decode("utf-8"))

    def test_cli_rejects_duplicate_json_object_keys(self):
        text = (
            '{"templateId":"0123456789ab","name":"模拟模板.xlsx",'
            '"locations":["甲表!E30"],"errors":{},'
            '"errors":{"甲表!E30":"#NAME?"}}'
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "duplicate.json"
            path.write_text(text, encoding="utf-8")
            result = subprocess.run(
                [sys.executable, "-B", str(SCRIPT), str(path)],
                cwd=ROOT,
                capture_output=True,
                check=False,
            )
        self.assertEqual(result.returncode, 1)
        self.assertEqual(result.stdout, b"")
        self.assertIn("duplicate JSON object key", result.stderr.decode("utf-8"))


if __name__ == "__main__":
    unittest.main()
