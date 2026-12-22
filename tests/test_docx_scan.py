from __future__ import annotations

import tempfile
import unittest
import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_COLOR_INDEX

from workpaper_quickfill.docx_scan import scan_docx, verify_word_outputs


def _save_docx(path: Path, paragraphs: list[tuple[str, bool]], *, header: str = "", footer: str = "") -> None:
    doc = Document()
    for text, highlighted in paragraphs:
        paragraph = doc.add_paragraph()
        run = paragraph.add_run(text)
        if highlighted:
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW
    section = doc.sections[0]
    if header:
        section.header.paragraphs[0].text = header
    if footer:
        section.footer.paragraphs[0].text = footer
    doc.save(path)


class DocxScanTests(unittest.TestCase):
    def test_scan_finds_placeholder_across_runs_and_highlight(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "sample.docx"
            doc = Document()
            paragraph = doc.add_paragraph()
            paragraph.add_run("{{")
            paragraph.add_run("company")
            paragraph.add_run("}}")
            run = doc.add_paragraph().add_run("需要替换")
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW
            doc.save(path)

            scan = scan_docx(
                path,
                placeholder_patterns=[re.compile(r"\{\{[^{}]+\}\}")],
            )
            self.assertTrue(scan["readable"])
            self.assertEqual(scan["placeholderCount"], 1)
            self.assertEqual(scan["placeholders"][0]["match"], "{{company}}")
            self.assertEqual(scan["highlightCount"], 1)
            self.assertEqual(scan["highlights"][0]["text"], "需要替换")

    def test_verify_word_outputs_passes_clean_output(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.docx"
            output = root / "output.docx"
            _save_docx(template, [("模板文字：{{company}}", False)])
            _save_docx(output, [("输出文字：某某有限公司", False)])

            result = verify_word_outputs(
                template,
                [output],
                stale_years=[2024],
                expected_count=1,
            )
            self.assertTrue(result["passed"])
            self.assertEqual(result["fileCount"], 1)
            self.assertTrue(result["checks"]["placeholders"]["passed"])
            self.assertEqual(result["failures"], [])

    def test_verify_word_outputs_catches_leftovers(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.docx"
            output = root / "output.docx"
            _save_docx(template, [("模板文字", False)])
            _save_docx(
                output,
                [
                    ("未填：{{company}}", False),
                    ("请替换", True),
                    ("2024年度", False),
                ],
                header="{{header}}",
            )

            result = verify_word_outputs(template, [output], stale_years=[2024])
            self.assertFalse(result["passed"])
            types = {item["type"] for item in result["failures"]}
            self.assertIn("word_placeholder_left", types)
            self.assertIn("word_highlight_left", types)
            self.assertIn("word_stale_year", types)
            self.assertEqual(result["checks"]["placeholders"]["hitCount"], 2)
            self.assertEqual(result["checks"]["staleYears"]["hitCount"], 1)

    def test_stale_year_after_digit_ending_paragraph_is_not_masked(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.docx"
            output = root / "output.docx"
            _save_docx(template, [("金额：1,000.00", False), ("模板段落", False)])
            _save_docx(output, [("金额：100.00", False), ("2024年度函证", False)])

            result = verify_word_outputs(template, [output], stale_years=[2024])
            self.assertFalse(result["passed"])
            self.assertEqual(result["checks"]["staleYears"]["hitCount"], 1)
            self.assertIn("word_stale_year", {item["type"] for item in result["failures"]})

    def test_verify_word_outputs_flags_unchanged_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.docx"
            output = root / "output.docx"
            _save_docx(template, [("没有变化的正文", False)])
            _save_docx(output, [("没有变化的正文", False)])

            result = verify_word_outputs(template, [output])
            self.assertFalse(result["passed"])
            self.assertEqual(
                [item["type"] for item in result["failures"]],
                ["word_output_unchanged"],
            )

            allowed = verify_word_outputs(template, [output], allow_unchanged=True)
            self.assertTrue(allowed["passed"])

    def test_verify_word_outputs_count_and_no_outputs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.docx"
            output = root / "output.docx"
            _save_docx(template, [("模板", False)])
            _save_docx(output, [("输出", False)])

            count_bad = verify_word_outputs(template, [output], expected_count=2)
            self.assertFalse(count_bad["passed"])
            self.assertIn(
                "word_output_count_mismatch",
                {item["type"] for item in count_bad["failures"]},
            )

            empty = verify_word_outputs(template, [])
            self.assertFalse(empty["passed"])
            self.assertIn("word_no_outputs", {item["type"] for item in empty["failures"]})

    def test_verify_word_outputs_catches_forbidden_sample_text(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.docx"
            output = root / "output.docx"
            _save_docx(template, [("示例科技有限公司", False)])
            _save_docx(output, [("示例科技有限公司", False), ("其他内容", False)])

            result = verify_word_outputs(
                template,
                [output],
                forbidden_terms=["示例"],
                allow_unchanged=True,
            )
            self.assertFalse(result["checks"]["forbiddenTerms"]["passed"])
            self.assertIn(
                "word_forbidden_term_left",
                {item["type"] for item in result["failures"]},
            )
            self.assertEqual(result["files"][0]["forbiddenTermCounts"]["示例"], 1)

    def test_verify_word_outputs_rejects_non_docx(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.docx"
            output = root / "output.doc"
            _save_docx(template, [("模板", False)])
            output.write_bytes(b"not a docx")
            result = verify_word_outputs(template, [output])
            self.assertFalse(result["passed"])
            self.assertIn("word_file_unreadable", {item["type"] for item in result["failures"]})


if __name__ == "__main__":
    unittest.main(verbosity=2)
