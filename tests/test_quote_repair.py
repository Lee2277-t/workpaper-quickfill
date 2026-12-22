from __future__ import annotations

import hashlib
import io
import json
import os
import re
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from workpaper_quickfill.errors import _FillError
from workpaper_quickfill.quote_preflight import scan_quote_issues
from workpaper_quickfill.quote_repair import (
    repair_formula_curly_quotes,
    repair_workbook_quotes,
    repair_workbook_quotes_batch,
    repair_workbook_quotes_from_args,
)

ROOT = Path(__file__).resolve().parents[1]
VERIFIER = Path(
    os.environ.get("WORKPAPER_VERIFIER_HOME", ROOT.parent / "workpaper-verifier")
)
AUDIT_VERIFY = VERIFIER / "audit_verify.py"
VERIFIER_READY = AUDIT_VERIFY.is_file() and (VERIFIER / "xlsx_fast.py").is_file()


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _set_cell_xml(
    xml: str, reference: str, inner: str, extra_attrs: str = ""
) -> str:
    pattern = re.compile(
        r'<c r="%s"(?P<attrs>[^>]*)>.*?</c>' % re.escape(reference),
        re.DOTALL,
    )
    match = pattern.search(xml)
    if match is None:
        raise AssertionError(f"fixture cell not found: {reference}")
    attrs = re.sub(r'\s+t="[^"]*"', "", match.group("attrs"))
    replacement = f'<c r="{reference}"{attrs}{extra_attrs}>{inner}</c>'
    return pattern.sub(lambda _m: replacement, xml, count=1)


def _build_synthetic_workbook(path: Path) -> None:
    book = Workbook()
    sheet = book.active
    sheet.title = "修复表"
    sheet["A1"] = "=IF(H1=1,1,””)"
    sheet["A2"] = '=IF(Z10="否","请在审计说明处说明为什么不执行函证程序“","")'
    sheet["A3"] = "=SUM(1,2)"
    sheet["A4"] = "=IF(A1=1,“是”,“否”)"
    sheet["B1"] = 1
    sheet["C1"] = 2
    sheet["D1"] = '=IF(E1=1,””,"")'
    sheet["D2"] = 0
    sheet["D3"] = 0
    sheet["E1"] = 1
    sheet["F1"] = "说明文本"
    sheet["H1"] = 1
    sheet["B2"] = "合并单元格"
    sheet.merge_cells("B2:C3")
    sheet["A1"].font = Font(bold=True)
    sheet["A2"].fill = PatternFill("solid", fgColor="FFFF00")
    data = book.create_sheet("数据")
    data["A1"] = 5
    data["A2"] = "普通文本"
    data["B1"] = "=SUM(A1,1)"
    book.save(path)

    with zipfile.ZipFile(path, "r") as archive:
        entries = [
            (info, archive.read(info.filename)) for info in archive.infolist()
        ]

    staging = path.with_name(path.stem + ".fixture.xlsx")
    with zipfile.ZipFile(staging, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, raw in entries:
            data_bytes = raw
            if info.filename == "xl/worksheets/sheet1.xml":
                text = raw.decode("utf-8")
                text = _set_cell_xml(
                    text,
                    "A1",
                    "<f>IF(H1=1,1,&#8221;&#8221;)</f><v>#NAME?</v>",
                    ' t="e"',
                )
                text = _set_cell_xml(
                    text,
                    "A4",
                    "<f>IF(A1=1,&#x201c;是&#x201d;,&#8220;否&#8221;)</f><v></v>",
                )
                text = _set_cell_xml(
                    text,
                    "B1",
                    '<f t="shared" ref="B1:C1" si="8">1+1</f>',
                )
                text = _set_cell_xml(text, "C1", '<f t="shared" si="8"/>')
                text = _set_cell_xml(
                    text,
                    "D1",
                    '<f t="shared" ref="D1:D3" si="0">'
                    'IF(E1=1,&#8221;&#8221;,"")</f><v>#NAME?</v>',
                    ' t="e"',
                )
                text = _set_cell_xml(text, "D2", '<f t="shared" si="0"/>')
                text = _set_cell_xml(text, "D3", '<f t="shared" si="0"/>')
                data_bytes = text.encode("utf-8")
            elif info.filename == "xl/workbook.xml":
                text = raw.decode("utf-8")
                text, count = re.subn(
                    r'(<calcPr\b[^>]*?)fullCalcOnLoad="[^"]*"',
                    r'\1fullCalcOnLoad="0"',
                    text,
                    count=1,
                )
                if count != 1:
                    raise AssertionError("fixture calcPr not found")
                data_bytes = text.encode("utf-8")
            archive.writestr(info, data_bytes)
    staging.replace(path)


def _build_clean_workbook(path: Path) -> None:
    book = Workbook()
    sheet = book.active
    sheet.title = "干净"
    sheet["A1"] = '=IF(A1=1,1,"")'
    sheet["A2"] = "=SUM(1,2)"
    sheet["A3"] = "普通文本"
    sheet["A4"] = '=IF(B1="否","请写“说明”","")'
    book.save(path)


def _worksheet_cells(path: Path, part: str = "xl/worksheets/sheet1.xml"):
    with zipfile.ZipFile(path, "r") as archive:
        root = ET.fromstring(archive.read(part))
    return {cell.get("r"): cell for cell in root.iterfind(".//{*}c")}


def _first_formula_child(cell: ET.Element) -> ET.Element:
    for child in cell:
        if _local(child.tag) == "f":
            return child
    raise AssertionError(f"cell {cell.get('r')} has no formula child")


class QuoteRepairTests(unittest.TestCase):
    def test_lexical_repair_boundaries(self) -> None:
        cases = [
            (
                'IF(A1="x",B1,””)',
                'IF(A1="x",B1,"")',
                2,
            ),
            (
                'IF(Z10="否","请在审计说明处说明为什么不执行函证程序“","")',
                'IF(Z10="否","请在审计说明处说明为什么不执行函证程序“","")',
                0,
            ),
            ("'表“A”'!A1", "'表“A”'!A1", 0),
            (
                "IF(A1=1,“是”,“否”)",
                'IF(A1=1,"是","否")',
                4,
            ),
            (
                'IF(A1="a""b",B1,””)',
                'IF(A1="a""b",B1,"")',
                2,
            ),
            (
                "'O''表“A”'!A1+1",
                "'O''表“A”'!A1+1",
                0,
            ),
            (
                '=IF(A1=1,“是”,“否”)',
                '=IF(A1=1,"是","否")',
                4,
            ),
            (
                'IF(A1=1,”x”,"请写“说明”")',
                'IF(A1=1,"x","请写“说明”")',
                2,
            ),
        ]
        for source, expected, replacements in cases:
            with self.subTest(source=source):
                repaired, count = repair_formula_curly_quotes(source)
                self.assertEqual(repaired, expected)
                self.assertEqual(count, replacements)

        with self.assertRaises(_FillError) as context:
            repair_formula_curly_quotes("IF(A1=1,”)")
        self.assertEqual(
            context.exception.failure_type, "quote_repair_formula_invalid"
        )

    def test_end_to_end_surgical_repair(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.xlsx"
            out = root / "repaired.xlsx"
            _build_synthetic_workbook(template)
            before_template_bytes = template.read_bytes()
            before_template_sha = _sha256(template)
            self.assertEqual(scan_quote_issues(template), ["修复表!A1"])

            result = repair_workbook_quotes(template=template, out=out)

            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            self.assertEqual(result["command"], "repair-quotes")
            self.assertEqual(result["template"], str(template.resolve()))
            self.assertEqual(result["out"], str(out.resolve()))
            self.assertFalse(result["dryRun"])
            self.assertTrue(result["changed"])
            self.assertEqual(result["repairedFormulaCount"], 3)
            self.assertEqual(result["unchangedFormulaCount"], 4)
            self.assertEqual(result["templateSha256"], before_template_sha)
            self.assertEqual(result["outputSha256"], _sha256(out))
            self.assertEqual(result["failures"], [])
            self.assertEqual(result["warnings"], [])
            self.assertGreater(result["crcCheckedEntries"], 0)
            self.assertEqual(
                [
                    (
                        cell["sheet"],
                        cell["cell"],
                        cell["before"],
                        cell["after"],
                        cell["replacements"],
                    )
                    for cell in result["repairedCells"]
                ],
                [
                    ("修复表", "A1", "IF(H1=1,1,””)", 'IF(H1=1,1,"")', 2),
                    ("修复表", "D1", 'IF(E1=1,””,"")', 'IF(E1=1,"","")', 2),
                    ("修复表", "A4", "IF(A1=1,“是”,“否”)", 'IF(A1=1,"是","否")', 4),
                ],
            )
            self.assertEqual(template.read_bytes(), before_template_bytes)
            self.assertEqual(scan_quote_issues(out), [])

            target_parts = {"xl/worksheets/sheet1.xml", "xl/workbook.xml"}
            with zipfile.ZipFile(template, "r") as source_zip, zipfile.ZipFile(
                out, "r"
            ) as output_zip:
                self.assertEqual(
                    [item.filename for item in source_zip.infolist()],
                    [item.filename for item in output_zip.infolist()],
                )
                changed_entries = set()
                for source_info in source_zip.infolist():
                    output_info = output_zip.getinfo(source_info.filename)
                    self.assertEqual(
                        output_info.date_time, source_info.date_time
                    )
                    self.assertEqual(
                        output_info.compress_type, source_info.compress_type
                    )
                    self.assertEqual(
                        output_info.external_attr, source_info.external_attr
                    )
                    self.assertEqual(
                        output_info.flag_bits, source_info.flag_bits
                    )
                    if output_info.CRC != source_info.CRC:
                        changed_entries.add(source_info.filename)
                    if source_info.filename not in target_parts:
                        self.assertEqual(
                            output_info.CRC,
                            source_info.CRC,
                            source_info.filename,
                        )
                        self.assertEqual(
                            output_info.file_size,
                            source_info.file_size,
                            source_info.filename,
                        )
                self.assertEqual(changed_entries, target_parts)

                output_workbook = ET.fromstring(
                    output_zip.read("xl/workbook.xml")
                )
                calc_pr = next(
                    element
                    for element in output_workbook.iter()
                    if _local(element.tag) == "calcPr"
                )
                self.assertEqual(calc_pr.get("fullCalcOnLoad"), "1")
                sheet_raw = output_zip.read("xl/worksheets/sheet1.xml")

            template_cells = _worksheet_cells(template)
            output_cells = _worksheet_cells(out)
            a1 = output_cells["A1"]
            self.assertIsNone(a1.get("t"))
            self.assertEqual(a1.get("s"), template_cells["A1"].get("s"))
            self.assertEqual([_local(child.tag) for child in a1], ["f"])
            self.assertEqual(
                _first_formula_child(a1).text, 'IF(H1=1,1,"")'
            )
            self.assertEqual(
                _first_formula_child(output_cells["A2"]).text,
                _first_formula_child(template_cells["A2"]).text,
            )
            self.assertEqual(
                _first_formula_child(output_cells["A4"]).text,
                'IF(A1=1,"是","否")',
            )
            self.assertEqual(
                _first_formula_child(output_cells["A3"]).text, "SUM(1,2)"
            )
            self.assertIn(b"&#8220;", sheet_raw)
            self.assertNotIn(b"&#x201c;", sheet_raw)
            self.assertIn(b'<mergeCell ref="B2:C3"/>', sheet_raw)

    def test_shared_formula_master_repair_and_followers(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.xlsx"
            out = root / "repaired.xlsx"
            _build_synthetic_workbook(template)

            result = repair_workbook_quotes(template=template, out=out)
            self.assertTrue(result["passed"], result["failures"])

            output_cells = _worksheet_cells(out)
            d1_formula = _first_formula_child(output_cells["D1"])
            self.assertEqual(d1_formula.get("t"), "shared")
            self.assertEqual(d1_formula.get("ref"), "D1:D3")
            self.assertEqual(d1_formula.get("si"), "0")
            self.assertEqual(d1_formula.text, 'IF(E1=1,"","")')
            self.assertIsNone(output_cells["D1"].get("t"))
            self.assertEqual(
                [_local(child.tag) for child in output_cells["D1"]], ["f"]
            )

            c1_formula = _first_formula_child(output_cells["C1"])
            self.assertIsNone(c1_formula.text)
            self.assertEqual(c1_formula.get("t"), "shared")
            self.assertEqual(c1_formula.get("si"), "8")
            self.assertIsNone(c1_formula.get("ref"))

            for follower in ("D2", "D3"):
                formula = _first_formula_child(output_cells[follower])
                self.assertIsNone(formula.text)
                self.assertEqual(formula.get("t"), "shared")
                self.assertEqual(formula.get("si"), "0")

            with zipfile.ZipFile(template, "r") as source_zip, zipfile.ZipFile(
                out, "r"
            ) as output_zip:
                template_raw = source_zip.read("xl/worksheets/sheet1.xml")
                output_raw = output_zip.read("xl/worksheets/sheet1.xml")
            self.assertEqual(
                template_raw.count(b"<f"), output_raw.count(b"<f")
            )
            self.assertIn(b'<f t="shared" si="8"/>', output_raw)

    def test_repeated_runs_are_byte_identical(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.xlsx"
            _build_synthetic_workbook(template)
            first_out = root / "first.xlsx"
            second_out = root / "second.xlsx"

            first = repair_workbook_quotes(template=template, out=first_out)
            second = repair_workbook_quotes(template=template, out=second_out)

            self.assertTrue(first["passed"], first["failures"])
            self.assertTrue(second["passed"], second["failures"])
            self.assertEqual(first["outputSha256"], second["outputSha256"])
            self.assertEqual(first_out.read_bytes(), second_out.read_bytes())
            self.assertEqual(first["repairedCells"], second["repairedCells"])

    def test_safety_guards_and_overwrite(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.xlsx"
            _build_synthetic_workbook(template)
            template_bytes = template.read_bytes()

            same = repair_workbook_quotes(
                template=template, out=template, overwrite=True
            )
            self.assertFalse(same["passed"])
            self.assertEqual(same["exitCode"], 2)
            self.assertEqual(
                same["failures"][0]["type"],
                "quote_repair_output_same_as_template",
            )
            self.assertEqual(template.read_bytes(), template_bytes)

            same_dry = repair_workbook_quotes(
                template=template, out=template, dry_run=True
            )
            self.assertFalse(same_dry["passed"])
            self.assertEqual(
                same_dry["failures"][0]["type"],
                "quote_repair_output_same_as_template",
            )

            existing = root / "exists.xlsx"
            existing.write_bytes(b"existing output")
            existing_sha = _sha256(existing)
            refused = repair_workbook_quotes(template=template, out=existing)
            self.assertFalse(refused["passed"])
            self.assertEqual(refused["exitCode"], 2)
            self.assertEqual(
                refused["failures"][0]["type"], "quote_repair_output_exists"
            )
            self.assertEqual(_sha256(existing), existing_sha)
            self.assertEqual(existing.read_bytes(), b"existing output")

            dry_existing_sha = _sha256(existing)
            dry_existing = repair_workbook_quotes(
                template=template, out=existing, dry_run=True
            )
            self.assertTrue(dry_existing["passed"], dry_existing["failures"])
            self.assertEqual(dry_existing["repairedFormulaCount"], 3)
            self.assertEqual(_sha256(existing), dry_existing_sha)

            overwritten = repair_workbook_quotes(
                template=template, out=existing, overwrite=True
            )
            self.assertTrue(overwritten["passed"], overwritten["failures"])
            self.assertEqual(overwritten["exitCode"], 0)
            self.assertNotEqual(_sha256(existing), existing_sha)
            self.assertEqual(overwritten["outputSha256"], _sha256(existing))
            self.assertEqual(scan_quote_issues(existing), [])

            dry_out = root / "dry.xlsx"
            dry = repair_workbook_quotes(
                template=template, out=dry_out, dry_run=True
            )
            self.assertTrue(dry["passed"], dry["failures"])
            self.assertEqual(dry["exitCode"], 0)
            self.assertIsNone(dry["outputSha256"])
            self.assertEqual(dry["crcCheckedEntries"], 0)
            self.assertTrue(dry["changed"])
            self.assertEqual(dry["repairedFormulaCount"], 3)
            self.assertEqual(len(dry["repairedCells"]), 3)
            self.assertFalse(dry_out.exists())
            self.assertEqual(template.read_bytes(), template_bytes)

            args_result = repair_workbook_quotes_from_args(
                SimpleNamespace(
                    template=str(template),
                    out=None,
                    overwrite=False,
                    dry_run=True,
                )
            )
            self.assertTrue(args_result["passed"], args_result["failures"])
            self.assertEqual(args_result["command"], "repair-quotes")
            self.assertEqual(args_result["repairedFormulaCount"], 3)
            self.assertFalse(
                [
                    path
                    for path in root.iterdir()
                    if path.name.startswith(".quote-repair-")
                ]
            )

            bad_suffix = repair_workbook_quotes(
                template=template, out=root / "out.xlsm"
            )
            self.assertFalse(bad_suffix["passed"])
            self.assertEqual(
                bad_suffix["failures"][0]["type"],
                "quote_repair_output_unsupported",
            )
            out_dir = root / "outdir.xlsx"
            out_dir.mkdir()
            dir_result = repair_workbook_quotes(template=template, out=out_dir)
            self.assertFalse(dir_result["passed"])
            self.assertEqual(
                dir_result["failures"][0]["type"],
                "quote_repair_output_is_dir",
            )

    def test_template_without_unquoted_curly_quotes_is_noop(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "clean.xlsx"
            out = root / "should-not-exist.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "干净"
            sheet["A1"] = '=IF(A1=1,1,"")'
            sheet["A2"] = "=SUM(1,2)"
            sheet["A3"] = "普通文本"
            sheet["A4"] = '=IF(B1="否","请写“说明”","")'
            book.save(template)
            before = template.read_bytes()

            result = repair_workbook_quotes(template=template, out=out)

            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            self.assertFalse(result["changed"])
            self.assertEqual(result["repairedFormulaCount"], 0)
            self.assertEqual(result["repairedCells"], [])
            self.assertEqual(result["unchangedFormulaCount"], 3)
            self.assertEqual(
                result["note"],
                "模板不含未加引号的中文弯引号公式，无需修复。",
            )
            self.assertIsNone(result["outputSha256"])
            self.assertEqual(result["crcCheckedEntries"], 0)
            self.assertFalse(out.exists())
            self.assertEqual(template.read_bytes(), before)
            self.assertEqual(sorted(p.name for p in root.iterdir()), ["clean.xlsx"])

    def test_invalid_repaired_formula_is_refused(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "broken.xlsx"
            out = root / "out.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "坏公式"
            sheet["A1"] = "=IF(A1=1,”)"
            book.save(template)
            before = template.read_bytes()

            result = repair_workbook_quotes(template=template, out=out)

            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertEqual(
                result["failures"][0]["type"], "quote_repair_formula_invalid"
            )
            self.assertEqual(result["repairedCells"], [])
            self.assertFalse(out.exists())
            self.assertEqual(template.read_bytes(), before)

    def test_cli_repair_quotes_subcommand_writes_and_dry_runs(self) -> None:
        from workpaper_quickfill import cli

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.xlsx"
            out = root / "repaired.xlsx"
            _build_synthetic_workbook(template)
            before = template.read_bytes()

            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--template",
                        str(template),
                        "--out",
                        str(out),
                        "--compact",
                    ]
                )
            self.assertEqual(code, 0)
            text = stdout.getvalue()
            self.assertEqual(text.count("\n"), 1)
            payload = json.loads(text)
            self.assertEqual(payload["command"], "repair-quotes")
            self.assertTrue(payload["passed"], payload["failures"])
            self.assertEqual(payload["repairedFormulaCount"], 3)
            self.assertEqual(payload["outputSha256"], _sha256(out))
            self.assertEqual(scan_quote_issues(out), [])
            self.assertEqual(template.read_bytes(), before)

            dry_out = root / "dry.xlsx"
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--template",
                        str(template),
                        "--out",
                        str(dry_out),
                        "--dry-run",
                        "--compact",
                    ]
                )
            self.assertEqual(code, 0)
            text = stdout.getvalue()
            self.assertEqual(text.count("\n"), 1)
            payload = json.loads(text)
            self.assertTrue(payload["dryRun"])
            self.assertEqual(payload["repairedFormulaCount"], 3)
            self.assertIsNone(payload["outputSha256"])
            self.assertFalse(dry_out.exists())
            self.assertEqual(template.read_bytes(), before)

            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--template",
                        str(template),
                        "--dry-run",
                        "--compact",
                    ]
                )
            self.assertEqual(code, 0)
            payload = json.loads(stdout.getvalue())
            self.assertIsNone(payload["out"])
            self.assertTrue(payload["passed"], payload["failures"])

    def test_batch_mixed_outcomes_and_duplicate_outputs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            needed = root / "needed.xlsx"
            clean = root / "clean.xlsx"
            dup_a = root / "dup_a.xlsx"
            dup_b = root / "dup_b.xlsx"
            _build_synthetic_workbook(needed)
            _build_clean_workbook(clean)
            _build_synthetic_workbook(dup_a)
            _build_synthetic_workbook(dup_b)
            original_bytes = {
                path: path.read_bytes() for path in (needed, clean, dup_a, dup_b)
            }
            out_needed = root / "out" / "needed.xlsx"
            out_clean = root / "out" / "clean.xlsx"
            out_dup = root / "out" / "dup.xlsx"
            missing = root / "missing.xlsx"
            missing_out = root / "out" / "missing.xlsx"

            result = repair_workbook_quotes_batch(
                [
                    {"template": str(needed), "out": str(out_needed)},
                    {"template": str(clean), "out": str(out_clean)},
                    {"template": str(dup_a), "out": str(out_dup)},
                    {"template": str(dup_b), "out": str(out_dup)},
                    {"template": str(missing), "out": str(missing_out)},
                ]
            )

            self.assertEqual(result["command"], "repair-quotes-batch")
            self.assertFalse(result["passed"])
            self.assertEqual(result["exitCode"], 2)
            self.assertEqual(result["total"], 5)
            self.assertEqual(result["repairedCount"], 1)
            self.assertEqual(result["unchangedCount"], 1)
            self.assertEqual(result["failedCount"], 3)
            self.assertEqual(result["totalRepairedFormulas"], 3)
            self.assertEqual(result["failures"], [])
            self.assertIsInstance(result["elapsedMs"], int)
            results = result["results"]
            self.assertEqual(len(results), 5)
            self.assertEqual(results[0]["out"], str(out_needed.resolve()))
            self.assertTrue(results[0]["passed"], results[0]["failures"])
            self.assertTrue(results[0]["changed"])
            self.assertEqual(results[0]["repairedFormulaCount"], 3)
            self.assertTrue(out_needed.is_file())
            self.assertEqual(scan_quote_issues(out_needed), [])

            self.assertTrue(results[1]["passed"], results[1]["failures"])
            self.assertFalse(results[1]["changed"])
            self.assertIsNone(results[1]["outputSha256"])
            self.assertFalse(out_clean.exists())

            for index in (2, 3):
                self.assertFalse(results[index]["passed"])
                self.assertEqual(results[index]["exitCode"], 2)
                self.assertEqual(
                    results[index]["failures"][0]["type"],
                    "quote_repair_duplicate_output",
                )
            self.assertFalse(out_dup.exists())

            self.assertFalse(results[4]["passed"])
            self.assertEqual(
                results[4]["failures"][0]["type"],
                "quote_repair_template_missing",
            )
            self.assertFalse(missing_out.exists())
            for path, raw in original_bytes.items():
                self.assertEqual(path.read_bytes(), raw)

    def test_batch_empty_and_invalid_jobs_are_rejected(self) -> None:
        for jobs in ([], (), None, "not-a-job-list"):
            with self.subTest(jobs=jobs):
                result = repair_workbook_quotes_batch(jobs)
                self.assertEqual(result["command"], "repair-quotes-batch")
                self.assertFalse(result["passed"])
                self.assertEqual(result["exitCode"], 2)
                self.assertEqual(result["total"], 0)
                self.assertEqual(result["repairedCount"], 0)
                self.assertEqual(result["unchangedCount"], 0)
                self.assertEqual(result["failedCount"], 0)
                self.assertEqual(result["totalRepairedFormulas"], 0)
                self.assertEqual(result["results"], [])
                self.assertEqual(
                    result["failures"][0]["type"],
                    "quote_repair_batch_empty",
                )
                self.assertIsInstance(result["elapsedMs"], int)

    def test_batch_item_flags_and_naming(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.xlsx"
            _build_synthetic_workbook(template)
            existing = root / "existing.xlsx"
            existing.write_bytes(b"old output")
            dry_out = root / "dry.xlsx"

            result = repair_workbook_quotes_batch(
                [
                    {
                        "template": str(template),
                        "out": str(existing),
                        "overwrite": True,
                    },
                    {
                        "template": str(template),
                        "out": str(dry_out),
                        "dryRun": True,
                    },
                ]
            )
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            self.assertEqual(result["repairedCount"], 2)
            self.assertEqual(result["totalRepairedFormulas"], 6)
            self.assertTrue(
                result["results"][0]["passed"], result["results"][0]["failures"]
            )
            self.assertEqual(scan_quote_issues(existing), [])
            self.assertTrue(result["results"][1]["dryRun"])
            self.assertFalse(dry_out.exists())

            # Batch-level dry_run leaves a job without an out path as a dry run.
            dry_batch = repair_workbook_quotes_batch(
                [{"template": str(template)}], dry_run=True
            )
            self.assertTrue(dry_batch["passed"], dry_batch["failures"])
            self.assertEqual(dry_batch["repairedCount"], 1)
            self.assertTrue(dry_batch["results"][0]["dryRun"])
            self.assertIsNone(dry_batch["results"][0]["out"])

            # Batch-level overwrite is ORed with the item flag.
            existing_again = root / "existing_again.xlsx"
            existing_again.write_bytes(b"old output")
            overwritten = repair_workbook_quotes_batch(
                [
                    {
                        "template": str(template),
                        "out": str(existing_again),
                        "overwrite": False,
                    }
                ],
                overwrite=True,
            )
            self.assertTrue(overwritten["passed"], overwritten["failures"])
            self.assertEqual(scan_quote_issues(existing_again), [])

    def test_cli_repair_quotes_batch_out_dir_manifest_and_conflicts(self) -> None:
        from workpaper_quickfill import cli

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            first = root / "first.xlsx"
            second = root / "second.xlsx"
            _build_synthetic_workbook(first)
            _build_synthetic_workbook(second)
            before = {path: path.read_bytes() for path in (first, second)}

            out_dir = root / "repaired"
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--template",
                        str(first),
                        "--template",
                        str(second),
                        "--out-dir",
                        str(out_dir),
                        "--compact",
                    ]
                )
            self.assertEqual(code, 0)
            text = stdout.getvalue()
            self.assertEqual(text.count("\n"), 1)
            payload = json.loads(text)
            self.assertEqual(payload["command"], "repair-quotes-batch")
            self.assertTrue(payload["passed"], payload["failures"])
            self.assertEqual(payload["total"], 2)
            self.assertEqual(payload["repairedCount"], 2)
            self.assertEqual(payload["failedCount"], 0)
            self.assertEqual(
                [item["out"] for item in payload["results"]],
                [
                    str((out_dir / "first.xlsx").resolve()),
                    str((out_dir / "second.xlsx").resolve()),
                ],
            )
            for name in ("first.xlsx", "second.xlsx"):
                self.assertEqual(scan_quote_issues(out_dir / name), [])

            dry_dir = root / "dry-out"
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--template",
                        str(first),
                        "--template",
                        str(second),
                        "--out-dir",
                        str(dry_dir),
                        "--dry-run",
                        "--compact",
                    ]
                )
            self.assertEqual(code, 0)
            payload = json.loads(stdout.getvalue())
            self.assertEqual(payload["command"], "repair-quotes-batch")
            self.assertTrue(all(item["dryRun"] for item in payload["results"]))
            self.assertFalse(dry_dir.exists())

            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--template",
                        str(first),
                        "--template",
                        str(second),
                        "--dry-run",
                        "--compact",
                    ]
                )
            self.assertEqual(code, 0)
            payload = json.loads(stdout.getvalue())
            self.assertEqual(payload["command"], "repair-quotes-batch")
            self.assertEqual(payload["total"], 2)
            self.assertTrue(payload["passed"], payload["failures"])

            manifest_dir = root / "manifests"
            manifest_dir.mkdir()
            manifest = manifest_dir / "repair.json"
            manifest.write_text(
                json.dumps(
                    {
                        "jobs": [
                            {
                                "template": "../first.xlsx",
                                "out": "../manifest-out/first.xlsx",
                            },
                            {
                                "template": "../second.xlsx",
                                "out": "../manifest-out/second.xlsx",
                            },
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    ["repair-quotes", "--manifest", str(manifest), "--compact"]
                )
            self.assertEqual(code, 0)
            payload = json.loads(stdout.getvalue())
            self.assertEqual(payload["command"], "repair-quotes-batch")
            self.assertTrue(payload["passed"], payload["failures"])
            self.assertEqual(payload["total"], 2)
            self.assertEqual(payload["results"][0]["template"], str(first.resolve()))
            self.assertEqual(
                payload["results"][0]["out"],
                str((root / "manifest-out" / "first.xlsx").resolve()),
            )
            self.assertTrue((root / "manifest-out" / "first.xlsx").is_file())
            self.assertTrue((root / "manifest-out" / "second.xlsx").is_file())

            array_manifest = manifest_dir / "array.json"
            array_manifest.write_text(
                json.dumps(
                    [
                        {
                            "template": "../first.xlsx",
                            "out": "../array-out/first.xlsx",
                        }
                    ],
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--manifest",
                        str(array_manifest),
                        "--dry-run",
                        "--compact",
                    ]
                )
            self.assertEqual(code, 0)
            payload = json.loads(stdout.getvalue())
            self.assertEqual(payload["command"], "repair-quotes-batch")
            self.assertTrue(payload["passed"], payload["failures"])
            self.assertTrue(payload["results"][0]["dryRun"])
            self.assertFalse((root / "array-out").exists())

            # Same basename from different directories collides in --out-dir.
            same_a = root / "same-a" / "dup.xlsx"
            same_b = root / "same-b" / "dup.xlsx"
            same_a.parent.mkdir()
            same_b.parent.mkdir()
            _build_synthetic_workbook(same_a)
            _build_synthetic_workbook(same_b)
            same_out = root / "same-out"
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--template",
                        str(same_a),
                        "--template",
                        str(same_b),
                        "--out-dir",
                        str(same_out),
                        "--compact",
                    ]
                )
            self.assertEqual(code, 2)
            payload = json.loads(stdout.getvalue())
            self.assertEqual(payload["command"], "repair-quotes-batch")
            self.assertEqual(payload["failedCount"], 2)
            for item in payload["results"]:
                self.assertEqual(
                    item["failures"][0]["type"],
                    "quote_repair_duplicate_output",
                )
            self.assertFalse((same_out / "dup.xlsx").exists())

            # --out-dir pointing at the template directory is refused per job.
            self_dir = root / "self-dir"
            self_dir.mkdir()
            self_template = self_dir / "same.xlsx"
            _build_synthetic_workbook(self_template)
            self_bytes = self_template.read_bytes()
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--template",
                        str(self_template),
                        "--out-dir",
                        str(self_dir),
                        "--compact",
                    ]
                )
            self.assertEqual(code, 2)
            payload = json.loads(stdout.getvalue())
            self.assertEqual(
                payload["results"][0]["failures"][0]["type"],
                "quote_repair_output_same_as_template",
            )
            self.assertEqual(self_template.read_bytes(), self_bytes)

            conflict = root / "conflict.xlsx"
            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--template",
                        str(first),
                        "--out",
                        str(conflict),
                        "--out-dir",
                        str(out_dir),
                        "--compact",
                    ]
                )
            self.assertEqual(code, 2)
            payload = json.loads(stdout.getvalue())
            self.assertFalse(payload["passed"])
            self.assertEqual(
                payload["failures"][0]["type"],
                "quote_repair_argument_conflict",
            )
            self.assertFalse(conflict.exists())

            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(["repair-quotes", "--compact"])
            self.assertEqual(code, 2)
            payload = json.loads(stdout.getvalue())
            self.assertFalse(payload["passed"])
            self.assertEqual(
                payload["failures"][0]["type"],
                "quote_repair_argument_missing",
            )

            stdout = io.StringIO()
            with redirect_stdout(stdout):
                code = cli.main(
                    [
                        "repair-quotes",
                        "--manifest",
                        str(root / "nope.json"),
                        "--compact",
                    ]
                )
            self.assertEqual(code, 2)
            payload = json.loads(stdout.getvalue())
            self.assertEqual(
                payload["failures"][0]["type"],
                "quote_repair_manifest_missing",
            )
            for path, raw in before.items():
                self.assertEqual(path.read_bytes(), raw)

    def test_repaired_copy_alias_supports_identify_and_describe_but_rejects_tamper(
        self,
    ) -> None:
        from workpaper_quickfill import subjects as subject_module

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            original = root / "template.xlsx"
            repaired = root / "repaired.xlsx"
            _build_synthetic_workbook(original)
            result = repair_workbook_quotes(template=original, out=repaired)
            self.assertTrue(result["passed"], result["failures"])
            original_sha = _sha256(original)
            repaired_sha = _sha256(repaired)
            layout = {"code": "EA", "name": "合成模板.xlsx", "tables": {}, "toc": {}}
            alias_path = root / "repaired_quote_aliases.json"
            repaired_locations = [
                f"{cell['sheet']}!{cell['cell']}"
                for cell in result["repairedCells"]
            ]
            alias_path.write_text(
                json.dumps(
                    {
                        "aliases": {
                            repaired_sha: {
                                "originalSha256": original_sha,
                                "originalTemplateId": original_sha[:12],
                                "code": "EA",
                                "name": "合成模板.xlsx",
                                "repairedFormulaCount": result[
                                    "repairedFormulaCount"
                                ],
                                "repairedLocations": repaired_locations,
                            }
                        }
                    },
                    ensure_ascii=False,
                ),
                "utf8",
            )
            with patch.object(
                subject_module,
                "_repaired_aliases_path",
                return_value=alias_path,
            ), patch.object(
                subject_module, "catalog", return_value={original_sha: layout}
            ), patch.object(
                subject_module, "scan_preflights", return_value=([], {})
            ), patch.object(
                subject_module,
                "_read_guidance",
                return_value={"EA": {}},
            ), patch.object(
                subject_module, "lookup_blank_errors", return_value={}
            ):
                self.assertEqual(
                    subject_module.identify(original), (original_sha[:12], layout)
                )
                self.assertEqual(
                    subject_module.identify(repaired), (original_sha[:12], layout)
                )
                self.assertEqual(
                    subject_module._resolve_template_key(repaired),
                    (original_sha, True, repaired_sha),
                )
                described = subject_module.describe(str(repaired))
                self.assertEqual(described["templateId"], original_sha[:12])
                self.assertIs(described["quoteRepairedCopy"], True)
                self.assertEqual(
                    described["repairedCopySha256"], repaired_sha[:12]
                )
                self.assertEqual(
                    described["repairedQuoteLocations"], repaired_locations
                )
                original_described = subject_module.describe(str(original))
                self.assertNotIn("quoteRepairedCopy", original_described)
                self.assertNotIn("repairedCopySha256", original_described)
                self.assertNotIn("repairedQuoteLocations", original_described)

                data = bytearray(repaired.read_bytes())
                data[len(data) // 2] ^= 0x01
                tampered = root / "tampered.xlsx"
                tampered.write_bytes(bytes(data))
                self.assertNotEqual(_sha256(tampered), repaired_sha)
                with self.assertRaises(_FillError) as context:
                    subject_module.identify(tampered)
                self.assertEqual(context.exception.failure_type, "subject_invalid")
                self.assertIn(
                    "模板与登记的 2024 原版不一致", context.exception.message
                )

    def test_repository_repaired_alias_file_is_complete_and_clean(self) -> None:
        from workpaper_quickfill import preflight_signoff as signoff
        from workpaper_quickfill import subjects as subject_module

        path = ROOT / "workpaper_quickfill" / "repaired_quote_aliases.json"
        raw = path.read_text("utf8")
        data = json.loads(raw)
        aliases = subject_module.repaired_quote_aliases()
        catalog = subject_module.catalog()
        self.assertEqual(len(aliases), 101)
        self.assertEqual(data["schemaVersion"], 1)
        self.assertEqual(data["count"], 101)
        self.assertEqual(data["totalRepairedFormulas"], 137)
        self.assertEqual(
            sum(record["repairedFormulaCount"] for record in aliases.values()),
            137,
        )
        total_locations = 0
        for digest, record in aliases.items():
            with self.subTest(digest=digest[:12]):
                self.assertRegex(digest, r"^[0-9a-f]{64}$")
                self.assertRegex(record["originalSha256"], r"^[0-9a-f]{64}$")
                self.assertIn(record["originalSha256"], catalog)
                original = catalog[record["originalSha256"]]
                self.assertEqual(
                    record["originalTemplateId"], record["originalSha256"][:12]
                )
                self.assertEqual(record["code"], original["code"])
                self.assertEqual(record["name"], original["name"])
                self.assertIs(type(record["repairedFormulaCount"]), int)
                self.assertGreater(record["repairedFormulaCount"], 0)
                locations = record.get("repairedLocations")
                self.assertIsInstance(locations, list)
                self.assertGreater(len(locations), 0)
                self.assertEqual(
                    len(locations), record["repairedFormulaCount"]
                )
                self.assertEqual(len(set(locations)), len(locations))
                self.assertEqual(
                    locations,
                    sorted(locations, key=signoff._location_sort_key),
                )
                for location in locations:
                    self.assertIsInstance(location, str)
                    self.assertNotIn("\\", location)
                    self.assertNotRegex(location, r"[A-Za-z]:")
                    self.assertEqual(
                        signoff._normalize_location(location), location
                    )
                total_locations += len(locations)
        self.assertEqual(total_locations, 137)
        self.assertNotIn("\\", raw)
        self.assertNotIn("file://", raw)
        self.assertIsNone(re.search(r"[A-Za-z]:/", raw))

    @unittest.skipUnless(VERIFIER_READY, "需要 workpaper-verifier")
    def test_repaired_workbook_passes_audit_verify(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.xlsx"
            out = root / "repaired.xlsx"
            _build_synthetic_workbook(template)
            result = repair_workbook_quotes(template=template, out=out)
            self.assertTrue(result["passed"], result["failures"])

            env = os.environ.copy()
            env.setdefault("PYTHONIOENCODING", "utf-8")
            env.setdefault("PYTHONUTF8", "1")
            proc = subprocess.run(
                [
                    sys.executable,
                    "-B",
                    str(AUDIT_VERIFY),
                    "verify",
                    "--delivered",
                    str(out),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                cwd=str(ROOT),
                env=env,
                timeout=120,
            )
            self.assertEqual(
                proc.returncode, 0, proc.stdout + "\n" + proc.stderr
            )
            payload = json.loads(proc.stdout)
            self.assertTrue(payload["passed"], payload.get("failures"))
            self.assertEqual(payload["failures"], [])


if __name__ == "__main__":
    unittest.main()
