"""R8 external-function cone equivalence and R6 explicit date cells."""

from __future__ import annotations

import json
import tempfile
import unittest
import zipfile
from datetime import date, datetime
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from test_external_functions import _build_workbook, _cell
from workpaper_quickfill import external_functions
from workpaper_quickfill.errors import _FillError
from workpaper_quickfill.excel_common import (
    _convert_fixed_value,
    _expected_cell_matches,
)
from workpaper_quickfill.excel_fill import _discover_tools, _plan_cells, fill_excel
from workpaper_quickfill.external_functions import (
    scan_external_functions,
    scan_preflights,
)


def _upstream_map(payload):
    return {
        (item["sheet"], item["cell"]): [
            (root["sheet"], root["cell"])
            for root in item["rootDirectCalls"]
        ]
        for item in payload["errorClassification"]["possibleUpstream"]
    }


class ExternalFunctionConeTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def build(self, sheets, name="sample.xlsx"):
        path = self.root / name
        _build_workbook(path, sheets)
        return path

    def test_cycle_and_root_through_root_match_the_full_graph(self):
        path = self.build(
            [
                {
                    "name": "图",
                    "cells": [
                        _cell("A1", '_xll.cw_clp("x")'),
                        _cell("A2", "A1+A3"),
                        _cell("A3", "A2+1"),
                        _cell("A4", "A3+1"),
                        _cell("B1", '_xll.cw_map("x",A4)'),
                        _cell("C1", "B1+1"),
                    ],
                }
            ]
        )
        errors = {
            "图!A1": "#NAME?",
            "图!A2": "#NAME?",
            "图!A3": "#NAME?",
            "图!A4": "#NAME?",
            "图!B1": "#NAME?",
            "图!C1": "#NAME?",
        }
        payload = scan_external_functions(path, errors)
        self.assertEqual(
            _upstream_map(payload),
            {
                ("图", "A2"): [("图", "A1")],
                ("图", "A3"): [("图", "A1")],
                ("图", "A4"): [("图", "A1")],
                # A1 reaches C1 only through the second direct-call root B1.
                ("图", "C1"): [("图", "A1"), ("图", "B1")],
            },
        )
        self.assertEqual(payload["errorClassification"]["unknownCause"], [])

    def test_cross_sheet_multihop_and_range_references(self):
        path = self.build(
            [
                {
                    "name": "源",
                    "cells": [
                        _cell("A1", '_xll.cw_clp("x")'),
                        _cell("A2", "1+1"),
                        _cell("A3", "SUM(A1:A2)+1"),
                    ],
                },
                {"name": "中间", "cells": [_cell("B1", "源!A3+1")]},
                {
                    "name": "汇总",
                    "cells": [
                        _cell("C1", "中间!B1+1"),
                        _cell("D1", "SUM(源!A1:A3)+1"),
                    ],
                },
            ]
        )
        errors = {
            "源!A1": "#NAME?",
            "源!A3": "#NAME?",
            "中间!B1": "#NAME?",
            "汇总!C1": "#NAME?",
            "汇总!D1": "#NAME?",
        }
        payload = scan_external_functions(path, errors)
        self.assertEqual(
            _upstream_map(payload),
            {
                ("源", "A3"): [("源", "A1")],
                ("中间", "B1"): [("源", "A1")],
                ("汇总", "C1"): [("源", "A1")],
                ("汇总", "D1"): [("源", "A1")],
            },
        )
        self.assertEqual(
            [(item["sheet"], item["cell"]) for item in payload["errorClassification"]["directCall"]],
            [("源", "A1")],
        )

    def test_roots_empty_or_missing_errors_parse_only_the_external_sheet(self):
        path = self.build(
            [
                {
                    "name": "外接",
                    "cells": [
                        _cell("A1", '_xll.cw_clp("x")'),
                        _cell("B1", "A1+1"),
                    ],
                },
                {"name": "普通一", "cells": [_cell("A1", "1+1")]},
                {"name": "普通二", "cells": [_cell("A1", "SUM(1,2)")]},
            ]
        )
        original = external_functions._formula_cells

        for call in (
            lambda: scan_external_functions(path, None),
            lambda: scan_external_functions(path, {}),
            lambda: scan_external_functions(path, {"外接!A1": "#NAME?"}),
            lambda: scan_preflights(path, None),
            lambda: scan_preflights(path, {}),
        ):
            parsed: list[bytes] = []

            def counting(raw):
                parsed.append(raw)
                return original(raw)

            with patch.object(external_functions, "_formula_cells", counting):
                call()
            self.assertEqual(len(parsed), 1)

    def test_cone_materialises_each_referenced_sheet_at_most_once(self):
        path = self.build(
            [
                {
                    "name": "源",
                    "cells": [
                        _cell("A1", '_xll.cw_clp("x")'),
                        _cell("A3", "SUM(A1:A2)+1"),
                    ],
                },
                {"name": "中间", "cells": [_cell("B1", "源!A3+1")]},
                {"name": "汇总", "cells": [_cell("C1", "中间!B1+1")]},
            ]
        )
        errors = {
            "源!A1": "#NAME?",
            "源!A3": "#NAME?",
            "中间!B1": "#NAME?",
            "汇总!C1": "#NAME?",
        }
        original = external_functions._formula_cells
        parsed: list[bytes] = []

        def counting(raw):
            parsed.append(raw)
            return original(raw)

        with patch.object(external_functions, "_formula_cells", counting):
            payload = scan_preflights(
                path,
                errors,
                broken_refs=[],
                broken_ref_details={
                    "actualErrorLocations": [],
                    "latentLocations": [],
                },
            )
        self.assertEqual(len(parsed), len(set(parsed)))
        self.assertEqual(len(parsed), 3)
        self.assertEqual(
            [(item["sheet"], item["cell"]) for item in payload[1]["errorClassification"]["possibleUpstream"]],
            [("源", "A3"), ("中间", "B1"), ("汇总", "C1")],
        )


def _make_date_template(path: Path) -> None:
    book = Workbook()
    targets = book.active
    targets.title = "目标"
    rows = book.create_sheet("明细")
    rows.append(["名称", "日期"])
    book.save(path)
    book.close()


def _make_date_source(path: Path) -> None:
    book = Workbook()
    sheet = book.active
    sheet.title = "源"
    sheet.append(["名称", "日期"])
    sheet.append(["甲", date(2024, 6, 30)])
    sheet.append(["乙", "2024/07/01"])
    sheet.append(["丙", datetime(2024, 8, 1, 9, 30)])
    book.save(path)
    book.close()


class DateCellPlanningTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.template = self.root / "template.xlsx"
        self.source = self.root / "source.xlsx"
        _make_date_template(self.template)
        _make_date_source(self.source)

    def plan(self, profile):
        return _plan_cells(
            template_path=self.template,
            data_path=self.source,
            profile=profile,
            profile_dir=self.root,
        )

    def test_date_fixed_and_row_plans_emit_date_without_text(self):
        profile = {
            "version": 1,
            "kind": "cells",
            "source": {"sheet": "源", "headerRow": 1},
            "fixed": [
                {"sheet": "目标", "cell": "A1", "value": "2024-12-31", "type": "date"},
                {"sheet": "目标", "cell": "B1", "value": date(2024, 12, 30), "type": "date"},
                {"sheet": "目标", "cell": "C1", "value": datetime(2024, 2, 29, 15, 30), "type": "date"},
                {"sheet": "目标", "cell": "D1", "value": "2024/01/02", "type": "date"},
                {"sheet": "目标", "cell": "E1", "source": "源!B2", "type": "date"},
                {"sheet": "目标", "cell": "F1", "value": "1900-03-01", "type": "date"},
                {"sheet": "目标", "cell": "G1", "value": "9999-12-31", "type": "date"},
            ],
            "rows": [
                {
                    "sheet": "明细",
                    "firstDataRow": 2,
                    "lastDataRow": 4,
                    "columns": {"name": "名称", "when": "日期"},
                    "map": [
                        {"target": "A", "from": "name", "type": "text"},
                        {"target": "B", "from": "when", "type": "date"},
                    ],
                }
            ],
        }
        plan = self.plan(profile)
        fixed = {op["cell"]: op for op in plan["ops"]["目标"]}
        self.assertEqual(
            fixed,
            {
                "A1": {"cell": "A1", "value": "2024-12-31", "date": True},
                "B1": {"cell": "B1", "value": "2024-12-30", "date": True},
                "C1": {"cell": "C1", "value": "2024-02-29", "date": True},
                "D1": {"cell": "D1", "value": "2024-01-02", "date": True},
                "E1": {"cell": "E1", "value": "2024-06-30", "date": True},
                "F1": {"cell": "F1", "value": "1900-03-01", "date": True},
                "G1": {"cell": "G1", "value": "9999-12-31", "date": True},
            },
        )
        for op in fixed.values():
            self.assertNotIn("text", op)
        rows = {
            (op["cell"], op["value"]): op for op in plan["ops"]["明细"]
        }
        self.assertEqual(
            rows,
            {
                ("A2", "甲"): {"cell": "A2", "value": "甲", "text": True},
                ("B2", "2024-06-30"): {"cell": "B2", "value": "2024-06-30", "date": True},
                ("A3", "乙"): {"cell": "A3", "value": "乙", "text": True},
                ("B3", "2024-07-01"): {"cell": "B3", "value": "2024-07-01", "date": True},
                ("A4", "丙"): {"cell": "A4", "value": "丙", "text": True},
                ("B4", "2024-08-01"): {"cell": "B4", "value": "2024-08-01", "date": True},
            },
        )
        self.assertEqual(
            plan["expected"][("目标", 1, 1)],
            {"value": "2024-12-31", "date": True},
        )
        self.assertEqual(
            plan["expected"][("明细", 2, 2)],
            {"value": "2024-06-30", "date": True},
        )

    def test_invalid_dates_are_rejected_as_source_value_errors(self):
        cases = [
            ("1900-02-28", "before Excel's reliable March 1900 epoch"),
            ("2024-13-01", "month out of range"),
            ("2024-02-30", "day out of range"),
            ("not-a-date", "non-date text"),
            ("2024-12/31", "mixed separators"),
        ]
        for value, label in cases:
            profile = {
                "version": 1,
                "kind": "cells",
                "fixed": [
                    {"sheet": "目标", "cell": "A1", "value": value, "type": "date"}
                ],
            }
            with self.subTest(value=value), self.assertRaises(_FillError) as caught:
                self.plan(profile)
            self.assertEqual(caught.exception.failure_type, "excel_source_value_invalid", label)

        bad_source = Workbook()
        sheet = bad_source.active
        sheet.title = "源"
        sheet.append(["名称", "日期"])
        sheet.append(["甲", "2024-13-01"])
        bad_path = self.root / "bad-source.xlsx"
        bad_source.save(bad_path)
        bad_source.close()
        profile = {
            "version": 1,
            "kind": "cells",
            "source": {"sheet": "源", "headerRow": 1},
            "rows": [
                {
                    "sheet": "明细",
                    "firstDataRow": 2,
                    "lastDataRow": 2,
                    "columns": {"when": "日期"},
                    "map": [{"target": "B", "from": "when", "type": "date"}],
                }
            ],
        }
        with self.assertRaises(_FillError) as caught:
            _plan_cells(
                template_path=self.template,
                data_path=bad_path,
                profile=profile,
                profile_dir=self.root,
            )
        self.assertEqual(caught.exception.failure_type, "excel_source_value_invalid")


class DateReadbackTests(unittest.TestCase):
    def test_date_readback_accepts_date_datetime_and_general_serial_only(self):
        book = Workbook()
        sheet = book.active
        sheet.title = "回读"
        serial = (date(2024, 12, 31) - date(1899, 12, 30)).days
        sheet["A1"] = date(2024, 12, 31)
        sheet["B1"] = datetime(2024, 12, 31, 23, 59)
        sheet["C1"] = "2024-12-31"
        sheet["D1"] = serial
        sheet["D1"].number_format = "General"
        sheet["E1"] = serial + 0.5
        sheet["E1"].number_format = "General"
        sheet["F1"] = serial + 1
        sheet["F1"].number_format = "General"
        sheet["G1"] = serial
        sheet["G1"].number_format = "0"
        sheet["H1"] = date(2024, 12, 30)
        sheet["I1"] = "2024/12/31"
        sheet["J1"] = "=DATE(2024,12,31)"
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "readback.xlsx"
            book.save(path)
            book.close()
            loaded = load_workbook(
                path, read_only=True, data_only=False, keep_links=False
            )
            try:
                cells = loaded["回读"]
                expected = {"value": "2024-12-31", "date": True}
                for coordinate in ("A1", "B1", "D1"):
                    self.assertTrue(
                        _expected_cell_matches(cells[coordinate], expected),
                        coordinate,
                    )
                for coordinate in (
                    "C1",
                    "E1",
                    "F1",
                    "G1",
                    "H1",
                    "I1",
                    "J1",
                ):
                    self.assertFalse(
                        _expected_cell_matches(cells[coordinate], expected),
                        coordinate,
                    )
            finally:
                loaded.close()

    def test_plain_text_period_end_conversion_is_unchanged(self):
        self.assertEqual(
            _convert_fixed_value(
                date(2024, 12, 31),
                text_flag=None,
                label="目录!F3",
                from_source=True,
            ),
            ("2024-12-31", True),
        )


class DateCellEndToEndTests(unittest.TestCase):
    def test_date_cells_fill_writes_real_serial_and_passes_real_audit(self):
        try:
            _discover_tools()
        except _FillError:
            self.skipTest("workpaper-verifier 工具不可用")
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "template.xlsx"
            book = Workbook()
            target = book.active
            target.title = "目标"
            target["A1"].number_format = "yyyy-mm-dd"
            detail = book.create_sheet("明细")
            detail["B2"].number_format = "yyyy-mm-dd"
            book.save(template)
            book.close()

            source = root / "source.xlsx"
            data_book = Workbook()
            sheet = data_book.active
            sheet.title = "源"
            sheet.append(["名称", "日期"])
            sheet.append(["甲", date(2024, 12, 31)])
            data_book.save(source)
            data_book.close()

            profile = root / "profile.json"
            profile.write_text(
                json.dumps(
                    {
                        "version": 1,
                        "kind": "cells",
                        "source": {"sheet": "源", "headerRow": 1},
                        "fixed": [
                            {
                                "sheet": "目标",
                                "cell": "A1",
                                "value": "2024-12-31",
                                "type": "date",
                            }
                        ],
                        "rows": [
                            {
                                "sheet": "明细",
                                "firstDataRow": 2,
                                "lastDataRow": 2,
                                "columns": {"when": "日期"},
                                "map": [
                                    {
                                        "target": "B",
                                        "from": "when",
                                        "type": "date",
                                    }
                                ],
                            }
                        ],
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            out = root / "out.xlsx"
            result = fill_excel(
                template=template,
                data=source,
                out=out,
                profile=profile,
                verify=True,
            )
            self.assertTrue(result["passed"], result["failures"])
            self.assertEqual(result["exitCode"], 0)
            self.assertTrue(result["fill"]["succeeded"])
            self.assertEqual(result["fill"]["writtenCells"], 2)
            self.assertEqual(result["fill"]["verifiedCells"], 2)

            with zipfile.ZipFile(out) as archive:
                sheet_xml = "".join(
                    archive.read(name).decode("utf-8")
                    for name in archive.namelist()
                    if name.startswith("xl/worksheets/sheet")
                    and name.endswith(".xml")
                )
            self.assertEqual(sheet_xml.count("<v>45657</v>"), 2)
            self.assertNotIn("inlineStr", sheet_xml)

            loaded = load_workbook(out, data_only=False)
            try:
                for sheet_name, coordinate in (("目标", "A1"), ("明细", "B2")):
                    cell = loaded[sheet_name][coordinate]
                    value = cell.value
                    if isinstance(value, datetime):
                        value = value.date()
                    self.assertEqual(value, date(2024, 12, 31))
                    self.assertEqual(cell.number_format, "yyyy-mm-dd")
            finally:
                loaded.close()


if __name__ == "__main__":
    unittest.main()
