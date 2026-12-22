from __future__ import annotations

import posixpath
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from openpyxl import Workbook

from workpaper_quickfill.external_functions import (
    scan_external_functions,
    scan_preflights,
)
from workpaper_quickfill.quote_preflight import scan_quote_issues


def _member(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target).lstrip("/")
    return posixpath.normpath(
        posixpath.join(posixpath.dirname(source_part), target)
    ).lstrip("/")


def _rewrite_worksheet_parts(source: Path, destination: Path) -> None:
    workbook_part = "xl/workbook.xml"
    rels_part = "xl/_rels/workbook.xml.rels"
    with zipfile.ZipFile(source, "r") as archive:
        workbook = ET.fromstring(archive.read(workbook_part))
        rels = ET.fromstring(archive.read(rels_part))
        rels_by_id = {item.get("Id"): item for item in rels}
        sheets = [item for item in workbook.iter() if item.tag.endswith("sheet")]
        moved: dict[str, tuple[str, bytes]] = {}
        for index, sheet in enumerate(sheets):
            rel_id = next(
                value for key, value in sheet.attrib.items() if key.endswith("}id")
            )
            rel = rels_by_id[rel_id]
            old_part = _member(workbook_part, rel.get("Target") or "")
            new_part = f"xl/worksheets/synthetic-{index}.xml"
            target = (
                f"worksheets/synthetic-{index}.xml"
                if index == 0
                else f"/xl/worksheets/synthetic-{index}.xml"
            )
            moved[old_part] = (new_part, archive.read(old_part))
            rel.set("Target", target)

        with zipfile.ZipFile(destination, "w", zipfile.ZIP_DEFLATED) as output:
            for info in archive.infolist():
                if info.filename in moved:
                    continue
                if info.filename == rels_part:
                    ET.register_namespace(
                        "", "http://schemas.openxmlformats.org/package/2006/relationships"
                    )
                    output.writestr(
                        info,
                        ET.tostring(rels, encoding="utf-8", xml_declaration=True),
                    )
                else:
                    output.writestr(info, archive.read(info.filename))
            for new_part, data in moved.values():
                output.writestr(new_part, data)


class QuotePreflightTests(unittest.TestCase):
    def test_detects_only_real_if_last_argument_and_preserves_workbook(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "synthetic.xlsx"
            book = Workbook()
            cover = book.active
            cover.title = "封面 表"
            cover["A1"] = "=IF(A1=1,1,””)"
            cover["B2"] = '=IF(A1=1,1,IF(B1=2,"””",””))'
            cover["E30"] = (
                '=IF(AND(D28="最高",C30="最高"),Sheet2!B16,'
                'IF(D28="低",1,””))'
            )
            cover["F31"] = "=IF(A1,1,””)+IF(B1,2,””)"
            cover["A3"] = '=IF(A1=1,1,"")'
            cover["B3"] = '=IF(A1=1,1,"””")'
            cover["C3"] = '=IF(A1=1,1,"x””y")'
            cover["D3"] = '=IF(A1=1,1,””&"")'
            cover["E3"] = "=IF(A1=1,””,2)"
            cover["F3"] = "=IF(A1=1,1,”)"
            cover["G3"] = "=SUM(1,””)"
            cover["H3"] = "=IFERROR(A1,””)"
            cover["I3"] = "=IFS(TRUE,1,TRUE,””)"
            cover["J3"] = "=IF(A1=1,1,IF(B1=2,””,3))"
            cover["K3"] = "””"
            cover["L3"] = "'=IF(A1=1,1,””)"

            clean = book.create_sheet("无公式")
            clean["A1"] = 123
            clean["B2"] = "普通文本"

            notes = book.create_sheet("说明")
            notes["A1"] = "””"
            notes["B2"] = "'=IF(A1,1,””)"
            notes["C3"] = '=IF(A1=1,1,"")'

            detail = book.create_sheet("明细")
            detail["B5"] = "=if(A1=1,1,””)"
            detail["C6"] = "=IF(A1=1,1, ”” )"
            detail["D7"] = "=IF(A1=1;1;””)"
            detail["E8"] = '=IF(A1=1,1,"”")'
            book.save(path)

            before_bytes = path.read_bytes()
            before_mtime = path.stat().st_mtime_ns
            issues = scan_quote_issues(path)

            self.assertEqual(
                issues,
                [
                    "封面 表!A1",
                    "封面 表!B2",
                    "封面 表!E30",
                    "封面 表!F31",
                    "明细!B5",
                    "明细!C6",
                    "明细!D7",
                ],
            )
            self.assertEqual(path.read_bytes(), before_bytes)
            self.assertEqual(path.stat().st_mtime_ns, before_mtime)

    def test_follows_workbook_relationships_and_sheet_names(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            original = root / "original.xlsx"
            custom = root / "custom.xlsx"
            book = Workbook()
            first = book.active
            first.title = "第一 表"
            first["D4"] = "=IF(A1=1,1,””)"
            first["A1"] = '=IF(A1=1,1,"")'
            second = book.create_sheet("第二表")
            second["B2"] = "=IF(A1=1,1,””)"
            second["C3"] = "=IF(A1=1,””,2)"
            book.save(original)
            _rewrite_worksheet_parts(original, custom)

            before = custom.read_bytes()
            issues = scan_quote_issues(str(custom))

            self.assertEqual(issues, ["第一 表!D4", "第二表!B2"])
            self.assertEqual(custom.read_bytes(), before)

    def test_returns_empty_for_clean_workbook_without_curly_quotes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "clean.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "干净"
            sheet["A1"] = '=IF(A1=1,1,"")'
            sheet["A2"] = "普通文本"
            sheet["A3"] = "=SUM(1,2)"
            second = book.create_sheet("无公式")
            second["B2"] = 42
            book.save(path)

            before = path.read_bytes()
            self.assertEqual(scan_quote_issues(path), [])
            self.assertEqual(path.read_bytes(), before)

    def test_combined_preflight_matches_separate_quote_and_external_scans(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "combined.xlsx"
            book = Workbook()
            first = book.active
            first.title = "封面 表"
            first["A1"] = "=IF(A1=1,1,””)"
            first["B1"] = '_xll.cw_clp("clp13")'
            first["C1"] = "=B1+1"
            second = book.create_sheet("明细 表")
            second["D4"] = "=IF(A1=1,1,””)"
            second["E4"] = '=IF(A1=1,1,"")'
            book.save(path)

            errors = {"封面 表!B1": "#NAME?", "封面 表!C1": "#NAME?"}
            self.assertEqual(
                scan_preflights(path, errors),
                (scan_quote_issues(path), scan_external_functions(path, errors)),
            )
            self.assertEqual(
                scan_preflights(path),
                (scan_quote_issues(path), scan_external_functions(path, None)),
            )


if __name__ == "__main__":
    unittest.main()
