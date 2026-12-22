"""Read-only location of formulas containing broken #REF! references."""

from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from test_external_functions import _build_workbook, _cell, _sheet_parts
from workpaper_quickfill import external_functions
from workpaper_quickfill.external_functions import (
    scan_external_functions,
    scan_preflights,
)
from workpaper_quickfill.quote_preflight import scan_quote_issues


def _cached_error(address, formula=None):
    cell = _cell(address, formula, value="#REF!")
    cell.set("t", "e")
    return cell


class BrokenReferenceTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def build(self, sheets, name="sample.xlsx"):
        path = self.root / name
        _build_workbook(path, sheets)
        return path

    def build_with_entities(self, entity, cells, name="entity.xlsx"):
        path = self.build([{"name": "实体", "cells": cells}], name=name)
        part = dict(_sheet_parts(path))["实体"]
        with zipfile.ZipFile(path) as archive:
            entries = {
                item.filename: archive.read(item.filename)
                for item in archive.infolist()
            }
        raw = entries[part]
        encoded = raw.replace(b"#REF!", entity.encode("ascii") + b"REF!")
        self.assertNotIn(b"#REF!", encoded)
        entries[part] = encoded
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
            for entry_name, data in entries.items():
                archive.writestr(entry_name, data)
        return path

    def test_appends_real_broken_references_in_worksheet_order(self):
        path = self.build(
            [
                {
                    "name": "Z 表",
                    "cells": [
                        _cell("C3", "=#REF!+#REF!"),
                        _cell("A1", "=IF(FALSE,#REF!,1)", value="1"),
                        _cell("B2", "=#REF!A1"),
                    ],
                },
                {
                    "name": "A 表",
                    "cells": [
                        _cell("D4", "=1+#REF!"),
                        _cell("A1", "=SUM(1,2)"),
                    ],
                },
            ]
        )
        before = path.read_bytes()
        broken = []
        result = scan_preflights(path, broken_refs=broken)
        self.assertEqual(
            result,
            (scan_quote_issues(path), scan_external_functions(path, None)),
        )
        self.assertEqual(
            broken,
            ["Z 表!A1", "Z 表!B2", "Z 表!C3", "A 表!D4"],
        )
        self.assertEqual(path.read_bytes(), before)

        errors = {"Z 表!A1": "#VALUE!"}
        with_errors = []
        result_with_errors = scan_preflights(
            path, errors, broken_refs=with_errors
        )
        self.assertEqual(
            result_with_errors,
            (scan_quote_issues(path), scan_external_functions(path, errors)),
        )
        self.assertEqual(with_errors, broken)

    def test_ignores_text_quoted_sheet_names_and_cached_error_values(self):
        path = self.build(
            [
                {
                    "name": "文本",
                    "cells": [
                        _cell("A1", "='#REF! 表'!A1"),
                        _cell("B1", '="#REF!"'),
                        _cell("C1", '=IF(A1=1,"a""#REF!""b",0)'),
                        _cached_error("D1", "=SUM(1,2)"),
                        _cached_error("E1"),
                    ],
                },
                {
                    "name": "#REF! 表",
                    "cells": [_cell("A1", "=1+1")],
                },
                {
                    "name": "真",
                    "cells": [
                        _cell("A1", "=#REF!A1"),
                        _cell("B1", "=SUM(Sheet1!#REF!)"),
                        _cell("C1", "='#REF! 表'!A1+#REF!"),
                    ],
                },
            ]
        )
        broken = []
        scan_preflights(path, broken_refs=broken)
        self.assertEqual(broken, ["真!A1", "真!B1", "真!C1"])

    def test_shared_formula_follower_reports_the_same_broken_reference(self):
        path = self.build([{"name": "表", "cells": [
            _cell("D3", "=IF(B3,#REF!,0)", shared={"si": 1, "ref": "D3:D4"}),
            _cell("D4", "", shared={"si": 1}),
        ]}])
        broken = []
        scan_preflights(path, broken_refs=broken)
        self.assertEqual(broken, ["表!D3", "表!D4"])

    def test_single_quoted_sheet_name_escapes_and_ignores_reference_text(self):
        path = self.build([{"name": "表", "cells": [
            _cell("A1", "='O''Brien #REF! 表'!A1"),
            _cell("B1", "='O''Brien #REF! 表'!A1+#REF!"),
        ]}])
        broken = []
        details = {"actualErrorLocations": [], "latentLocations": []}
        scan_preflights(path, broken_refs=broken, broken_ref_details=details)
        self.assertEqual(broken, ["表!B1"])
        self.assertEqual(
            details,
            {"actualErrorLocations": [], "latentLocations": ["表!B1"]},
        )

    def test_xml_character_entities_are_prefiltered_and_recognised(self):
        for index, entity in enumerate(("&#35;", "&#x23;")):
            path = self.build_with_entities(
                entity,
                [
                    _cached_error("A1", "=#REF!"),
                    _cell("B1", "=1+#REF!", value="1"),
                ],
                name=f"entity{index}.xlsx",
            )
            broken = []
            details = {"actualErrorLocations": [], "latentLocations": []}
            scan_preflights(path, broken_refs=broken, broken_ref_details=details)
            self.assertEqual(broken, ["实体!A1", "实体!B1"])
            self.assertEqual(details["actualErrorLocations"], ["实体!A1"])
            self.assertEqual(details["latentLocations"], ["实体!B1"])

    def test_broken_ref_details_separates_actual_errors_from_latent_refs(self):
        path = self.build([{"name": "表", "cells": [
            _cell("A1", "=#REF!"),
            _cached_error("B1", "=#REF!"),
            _cell("C1", '=IF(F35="是",INDEX((#REF!),1,1)," ")', value=" "),
            _cell("D1", "=SUMIF(A1:A3,#REF!,B1:B3)", value="0"),
        ]}])
        errors = {"表!A1": "#REF!"}
        broken = []
        details = {"actualErrorLocations": [], "latentLocations": []}
        scan_preflights(
            path, errors, broken_refs=broken, broken_ref_details=details
        )
        self.assertEqual(broken, ["表!A1", "表!B1", "表!C1", "表!D1"])
        self.assertEqual(
            details["actualErrorLocations"], ["表!A1", "表!B1"]
        )
        self.assertEqual(details["latentLocations"], ["表!C1", "表!D1"])
        self.assertFalse(
            set(details["actualErrorLocations"]) & set(details["latentLocations"])
        )
        self.assertEqual(
            set(details["actualErrorLocations"]) | set(details["latentLocations"]),
            set(broken),
        )

        scan_preflights(
            path, errors, broken_refs=broken, broken_ref_details=details
        )
        self.assertEqual(broken, ["表!A1", "表!B1", "表!C1", "表!D1"])
        self.assertEqual(
            details,
            {
                "actualErrorLocations": ["表!A1", "表!B1"],
                "latentLocations": ["表!C1", "表!D1"],
            },
        )

        broken = []
        details = {"actualErrorLocations": [], "latentLocations": []}
        scan_preflights(
            path, {}, broken_refs=broken, broken_ref_details=details
        )
        self.assertEqual(details["actualErrorLocations"], ["表!B1"])
        self.assertEqual(
            details["latentLocations"], ["表!A1", "表!C1", "表!D1"]
        )

    def test_broken_ref_details_can_be_a_list_of_classified_locations(self):
        path = self.build([{"name": "表", "cells": [
            _cached_error("A1", "=#REF!"),
            _cell("B1", '=IF(F35="是",INDEX((#REF!),1,1)," ")', value=" "),
        ]}])
        records = []
        scan_preflights(path, broken_ref_details=records)
        self.assertEqual(records, [
            {"location": "表!A1", "classification": "actualError"},
            {"location": "表!B1", "classification": "latent"},
        ])
        scan_preflights(path, broken_ref_details=records)
        self.assertEqual(len(records), 2)

    def test_shared_translation_failure_is_conservative(self):
        path = self.build([{"name": "表", "cells": [
            _cell("D3", "=IF(B3,#REF!,0)", shared={"si": 1, "ref": "D3:D4"}),
            _cell("D4", "", shared={"si": 1}),
        ]}])

        class FailingTranslator:
            def __init__(self, *args, **kwargs):
                pass

            def translate_formula(self, destination):
                raise RuntimeError("translation failed")

        broken = []
        with patch.object(external_functions, "Translator", FailingTranslator):
            scan_preflights(path, broken_refs=broken)
        self.assertEqual(broken, ["表!D3", "表!D4"])

    def test_empty_list_has_no_duplicates_across_repeated_scans(self):
        path = self.build(
            [
                {
                    "name": "表",
                    "cells": [
                        _cell("A1", "=#REF!+#REF!"),
                        _cell("A2", "=IF(1=1,1,#REF!)"),
                    ],
                }
            ]
        )
        broken = []
        scan_preflights(path, broken_refs=broken)
        self.assertEqual(broken, ["表!A1", "表!A2"])
        scan_preflights(path, broken_refs=broken)
        self.assertEqual(broken, ["表!A1", "表!A2"])

    def test_each_worksheet_is_parsed_once_for_all_preflights(self):
        path = self.build(
            [
                {
                    "name": "表 一",
                    "cells": [
                        _cell("A1", "=IF(A1=1,1,””)"),
                        _cell("B1", '_xll.cw_clp("x")'),
                        _cell("C1", "=#REF!"),
                    ],
                },
                {
                    "name": "表二",
                    "cells": [_cell("A1", "=#REF!A1")],
                },
            ]
        )
        original = external_functions._formula_cells
        calls = []

        def counting(raw):
            calls.append(raw)
            return original(raw)

        broken = []
        with patch.object(external_functions, "_formula_cells", counting):
            scan_preflights(path, broken_refs=broken)
        self.assertEqual(len(calls), 2)
        self.assertEqual(broken, ["表 一!C1", "表二!A1"])

    def test_each_worksheet_is_parsed_once_with_broken_details(self):
        path = self.build(
            [
                {
                    "name": "表 一",
                    "cells": [
                        _cached_error("A1", "=#REF!"),
                        _cell("B1", '=IF(F35="是",INDEX((#REF!),1,1)," ")', value=" "),
                    ],
                },
                {
                    "name": "表二",
                    "cells": [_cached_error("A1", "=#REF!")],
                },
            ]
        )
        original = external_functions._formula_cells
        calls = []

        def counting(raw):
            calls.append(raw)
            return original(raw)

        broken = []
        details = {"actualErrorLocations": [], "latentLocations": []}
        with patch.object(external_functions, "_formula_cells", counting):
            scan_preflights(
                path, broken_refs=broken, broken_ref_details=details
            )
        self.assertEqual(len(calls), 2)
        self.assertEqual(broken, ["表 一!A1", "表 一!B1", "表二!A1"])
        self.assertEqual(
            details,
            {
                "actualErrorLocations": ["表 一!A1", "表二!A1"],
                "latentLocations": ["表 一!B1"],
            },
        )


if __name__ == "__main__":
    unittest.main()
