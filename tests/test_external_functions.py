"""Read-only external add-in function location in worksheet formulas."""

from __future__ import annotations

import json
import posixpath
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from workpaper_quickfill import subjects as subject_module
from workpaper_quickfill.cli import build_parser, dispatch
from workpaper_quickfill.external_functions import (
    scan_external_functions,
    scan_preflights,
)
from workpaper_quickfill.quote_preflight import scan_quote_issues
from scripts.external_function_report import render_report


SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
ET.register_namespace("", SHEET_NS)


def _column_index(letters: str) -> int:
    value = 0
    for char in letters.upper():
        value = value * 26 + ord(char) - 64
    return value


def _cell(addr: str, formula: str | None = None, *, shared=None, value=None):
    element = ET.Element(f"{{{SHEET_NS}}}c", {"r": addr})
    if formula is not None:
        if formula.startswith("="):
            formula = formula[1:]
        attrs = {}
        if shared is not None:
            attrs["t"] = "shared"
            attrs["si"] = str(shared["si"])
            if shared.get("ref"):
                attrs["ref"] = shared["ref"]
        node = ET.SubElement(element, f"{{{SHEET_NS}}}f", attrs)
        if formula:
            node.text = formula
    if value is not None:
        node = ET.SubElement(element, f"{{{SHEET_NS}}}v")
        node.text = str(value)
    return element


def _worksheet_xml(cells, merges=()):
    root = ET.Element(f"{{{SHEET_NS}}}worksheet")
    data = ET.SubElement(root, f"{{{SHEET_NS}}}sheetData")
    rows: dict[int, list] = {}
    for cell in cells:
        ref = cell.get("r")
        digits = "".join(char for char in ref if char.isdigit())
        rows.setdefault(int(digits), []).append(cell)
    for row_number in sorted(rows):
        row = ET.SubElement(
            data, f"{{{SHEET_NS}}}row", {"r": str(row_number)}
        )
        for cell in sorted(
            rows[row_number],
            key=lambda item: _column_index(
                "".join(char for char in item.get("r") if char.isalpha())
            ),
        ):
            row.append(cell)
    if merges:
        merge_cells = ET.SubElement(
            root, f"{{{SHEET_NS}}}mergeCells", {"count": str(len(merges))}
        )
        for ref in merges:
            ET.SubElement(merge_cells, f"{{{SHEET_NS}}}mergeCell", {"ref": ref})
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _sheet_parts(path: Path):
    with zipfile.ZipFile(path) as archive:
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {item.get("Id"): item.get("Target") for item in rels}
        for sheet in workbook.iter():
            if sheet.tag.rsplit("}", 1)[-1] != "sheet":
                continue
            rel_id = next(
                value for key, value in sheet.attrib.items() if key.endswith("}id")
            )
            target = targets[rel_id]
            if target.startswith("/"):
                part = posixpath.normpath(target).lstrip("/")
            else:
                part = posixpath.normpath(posixpath.join("xl", target))
            yield sheet.get("name"), part


def _build_workbook(path: Path, sheets):
    book = Workbook()
    book.active.title = sheets[0]["name"]
    if sheets[0].get("state"):
        book.active.sheet_state = sheets[0]["state"]
    for sheet in sheets[1:]:
        worksheet = book.create_sheet(sheet["name"])
        if sheet.get("state"):
            worksheet.sheet_state = sheet["state"]
    book.save(path)
    book.close()

    parts = dict(_sheet_parts(path))
    with zipfile.ZipFile(path) as archive:
        entries = {item.filename: archive.read(item.filename) for item in archive.infolist()}
    for sheet in sheets:
        entries[parts[sheet["name"]]] = _worksheet_xml(
            sheet.get("cells", ()), sheet.get("merges", ())
        )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in entries.items():
            archive.writestr(name, data)


def _rewrite_sheet_targets(path: Path, targets):
    """Move worksheet parts and retarget the workbook relationships."""

    old_parts = dict(_sheet_parts(path))
    with zipfile.ZipFile(path) as archive:
        entries = {item.filename: archive.read(item.filename) for item in archive.infolist()}
    workbook = ET.fromstring(entries["xl/workbook.xml"])
    rels = ET.fromstring(entries["xl/_rels/workbook.xml.rels"])
    rel_by_sheet = {}
    for sheet in workbook.iter():
        if sheet.tag.rsplit("}", 1)[-1] != "sheet":
            continue
        rel_id = next(
            value for key, value in sheet.attrib.items() if key.endswith("}id")
        )
        rel_by_sheet[sheet.get("name")] = rel_id
    rel_elements = {item.get("Id"): item for item in rels}
    for sheet_name, (part, target) in targets.items():
        entries[part] = entries.pop(old_parts[sheet_name])
        rel_elements[rel_by_sheet[sheet_name]].set("Target", target)
    entries["xl/_rels/workbook.xml.rels"] = ET.tostring(
        rels, encoding="utf-8", xml_declaration=True
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name in sorted(entries):
            archive.writestr(name, entries[name])


def _call_identities(payload):
    return [
        (
            call["sheet"],
            call["cell"],
            tuple(call["functions"]),
            call["callCount"],
            call["blankRecalcError"],
        )
        for call in payload["calls"]
    ]


class ExternalFunctionTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def build(self, sheets, name="sample.xlsx"):
        path = self.root / name
        _build_workbook(path, sheets)
        return path

    def test_locates_direct_calls_and_reuses_known_errors(self):
        path = self.build(
            [
                {
                    "name": "汇总 表",
                    "cells": [
                        _cell(
                            "A1",
                            'CONCATENATE("截止日期：",TEXT(_xll.cw_clp("clp13"),'
                            '"yyyy年m月d日"))',
                        ),
                        _cell("B1", '"_xll.cw_clp(1)"'),
                        _cell("C1", "1/0"),
                        _cell("E1", '_xll.cw_map("BU:sub",$A$1)-_xll.cw_map("BR:sub",$A$1)'),
                        _cell("F1", "_xlfn.XLOOKUP(A1,B:B,C:C)"),
                        _cell("G1", "'成本!明细 表'!A1"),
                        _cell("H1", "SUM('成本!明细 表'!A1:B2)"),
                    ],
                },
                {
                    "name": "成本!明细 表",
                    "cells": [
                        _cell("A1", '_xll.cw_clp("clp13")'),
                        _cell("B1", "_xll.cw_actdesc(A1)"),
                        _cell("C1", '"_xll.cw_map(1)"'),
                    ],
                },
            ]
        )
        errors = {
            "汇总 表!A1": "#NAME?",
            "汇总 表!C1": "#DIV/0!",
            "汇总 表!E1": "#NAME?",
            "汇总 表!G1": "#NAME?",
            "汇总 表!H1": "#NAME?",
            "成本!明细 表!A1": "#NAME?",
            "成本!明细 表!B1": "#NAME?",
        }
        before = path.read_bytes()
        before_mtime = path.stat().st_mtime_ns
        payload = scan_external_functions(path, errors)
        self.assertEqual(path.read_bytes(), before)
        self.assertEqual(path.stat().st_mtime_ns, before_mtime)

        self.assertEqual(payload["functionPrefix"], "_xll.")
        self.assertEqual(
            _call_identities(payload),
            [
                ("汇总 表", "A1", ("_xll.cw_clp",), 1, "#NAME?"),
                ("汇总 表", "E1", ("_xll.cw_map",), 2, "#NAME?"),
                ("成本!明细 表", "A1", ("_xll.cw_clp",), 1, "#NAME?"),
                ("成本!明细 表", "B1", ("_xll.cw_actdesc",), 1, "#NAME?"),
            ],
        )
        self.assertEqual(
            payload["functionCellCounts"],
            {"_xll.cw_clp": 2, "_xll.cw_map": 1, "_xll.cw_actdesc": 1},
        )

        classification = payload["errorClassification"]
        self.assertEqual(
            [(item["sheet"], item["cell"], item["error"]) for item in classification["directCall"]],
            [
                ("汇总 表", "A1", "#NAME?"),
                ("汇总 表", "E1", "#NAME?"),
                ("成本!明细 表", "A1", "#NAME?"),
                ("成本!明细 表", "B1", "#NAME?"),
            ],
        )
        upstream = {
            (item["sheet"], item["cell"]): [
                (root["sheet"], root["cell"]) for root in item["rootDirectCalls"]
            ]
            for item in classification["possibleUpstream"]
        }
        self.assertEqual(
            upstream,
            {
                ("汇总 表", "G1"): [("成本!明细 表", "A1")],
                ("汇总 表", "H1"): [("成本!明细 表", "A1"), ("成本!明细 表", "B1")],
            },
        )
        self.assertEqual(
            [(item["sheet"], item["cell"], item["error"]) for item in classification["unknownCause"]],
            [("汇总 表", "C1", "#DIV/0!")],
        )

    def test_shared_formulas_are_translated_for_followers(self):
        path = self.build(
            [
                {
                    "name": "共享",
                    "cells": [
                        _cell("A2", '_xll.cw_clp("clp13")'),
                        _cell("B2", 'A2&"x"', shared={"ref": "B2:B4", "si": 0}),
                        _cell("D2", '_xll.cw_clp("clp13")', shared={"ref": "D2:D3", "si": 1}),
                        _cell("E2", '_xll.cw_clp("clp13")'),
                        _cell("F2", 'E2&"y"'),
                        _cell("A3", "1+1"),
                        _cell("B3", "", shared={"si": 0}),
                        _cell("D3", "", shared={"si": 1}),
                        _cell("A4", '_xll.cw_clp("clp13")'),
                        _cell("B4", "", shared={"si": 0}),
                    ],
                }
            ]
        )
        errors = {
            "共享!A2": "#NAME?",
            "共享!A4": "#NAME?",
            "共享!B2": "#NAME?",
            "共享!B3": "#VALUE!",
            "共享!B4": "#NAME?",
            "共享!D2": "#NAME?",
            "共享!D3": "#NAME?",
            "共享!F2": "#NAME?",
        }
        payload = scan_external_functions(path, errors)
        self.assertEqual(
            _call_identities(payload),
            [
                ("共享", "A2", ("_xll.cw_clp",), 1, "#NAME?"),
                ("共享", "D2", ("_xll.cw_clp",), 1, "#NAME?"),
                ("共享", "E2", ("_xll.cw_clp",), 1, None),
                ("共享", "D3", ("_xll.cw_clp",), 1, "#NAME?"),
                ("共享", "A4", ("_xll.cw_clp",), 1, "#NAME?"),
            ],
        )
        self.assertEqual(payload["functionCellCounts"], {"_xll.cw_clp": 5})
        classification = payload["errorClassification"]
        self.assertEqual(
            [(item["sheet"], item["cell"]) for item in classification["directCall"]],
            [("共享", "A2"), ("共享", "D2"), ("共享", "D3"), ("共享", "A4")],
        )
        upstream = {
            (item["sheet"], item["cell"]): [
                (root["sheet"], root["cell"]) for root in item["rootDirectCalls"]
            ]
            for item in classification["possibleUpstream"]
        }
        self.assertEqual(
            upstream,
            {
                ("共享", "B2"): [("共享", "A2")],
                ("共享", "B4"): [("共享", "A4")],
            },
        )
        self.assertEqual(
            [(item["sheet"], item["cell"], item["error"]) for item in classification["unknownCause"]],
            [("共享", "F2", "#NAME?"), ("共享", "B3", "#VALUE!")],
        )

    def test_reads_formula_in_merged_non_anchor_cell(self):
        path = self.build(
            [
                {
                    "name": "合并",
                    "cells": [_cell("C2", '_xll.cw_clp("clp13")')],
                    "merges": ["B2:C2"],
                }
            ]
        )
        payload = scan_external_functions(path, {"合并!C2": "#NAME?"})
        self.assertEqual(
            _call_identities(payload),
            [("合并", "C2", ("_xll.cw_clp",), 1, "#NAME?")],
        )
        self.assertEqual(
            [(item["cell"], item["error"]) for item in payload["errorClassification"]["directCall"]],
            [("C2", "#NAME?")],
        )

    def test_sheet_names_with_spaces_bangs_and_apostrophes(self):
        path = self.build(
            [
                {
                    "name": "成本!明细 表",
                    "cells": [_cell("A1", '_xll.cw_clp("clp13")')],
                },
                {
                    "name": "O'Brien 汇总 ",
                    "cells": [
                        _cell("A1", "'成本!明细 表'!A1&\"x\""),
                        _cell("C1", '_xll.cw_clp("clp13")'),
                    ],
                },
                {
                    "name": "链 表",
                    "state": "hidden",
                    "cells": [_cell("A1", "'O''Brien 汇总 '!C1&\"y\"")],
                },
            ]
        )
        errors = {
            "成本!明细 表!A1": "#NAME?",
            "O'Brien 汇总 !A1": "#NAME?",
            "O'Brien 汇总 !C1": "#NAME?",
            "链 表!A1": "#NAME?",
        }
        payload = scan_external_functions(path, errors)
        self.assertEqual(
            _call_identities(payload),
            [
                ("成本!明细 表", "A1", ("_xll.cw_clp",), 1, "#NAME?"),
                ("O'Brien 汇总 ", "C1", ("_xll.cw_clp",), 1, "#NAME?"),
            ],
        )
        classification = payload["errorClassification"]
        self.assertEqual(
            [(item["sheet"], item["cell"]) for item in classification["directCall"]],
            [("成本!明细 表", "A1"), ("O'Brien 汇总 ", "C1")],
        )
        upstream = {
            (item["sheet"], item["cell"]): [
                (root["sheet"], root["cell"]) for root in item["rootDirectCalls"]
            ]
            for item in classification["possibleUpstream"]
        }
        self.assertEqual(
            upstream,
            {
                ("O'Brien 汇总 ", "A1"): [("成本!明细 表", "A1")],
                ("链 表", "A1"): [("O'Brien 汇总 ", "C1")],
            },
        )
        self.assertEqual(classification["unknownCause"], [])

    def test_follows_workbook_relationships_for_sheet_names(self):
        path = self.build(
            [
                {"name": "甲", "cells": [_cell("A1", '_xll.cw_clp("x")')]},
                {"name": "乙", "cells": [_cell("B2", '_xll.cw_map("y",A1)')]},
            ],
            name="relationships.xlsx",
        )
        _rewrite_sheet_targets(
            path,
            {
                "甲": ("xl/worksheets/z.xml", "/xl/worksheets/z.xml"),
                "乙": ("xl/worksheets/a.xml", "worksheets/a.xml"),
            },
        )
        payload = scan_external_functions(
            path, {"甲!A1": "#NAME?", "乙!B2": "#NAME?"}
        )
        self.assertEqual(
            _call_identities(payload),
            [
                ("甲", "A1", ("_xll.cw_clp",), 1, "#NAME?"),
                ("乙", "B2", ("_xll.cw_map",), 1, "#NAME?"),
            ],
        )

    def test_function_scope_case_and_multi_call_counts(self):
        path = self.build(
            [
                {
                    "name": "函数",
                    "cells": [
                        _cell("A1", '_XLL.CW_CLP("x")'),
                        _cell("A2", "_xlfn.XLOOKUP(B1,B:B,C:C)"),
                        _cell("A3", '_xll.cw_map("x",A1)+_xll.cw_map("y",A1)'),
                        _cell("A4", '"_xll.cw_clp(1)"'),
                        _cell("A5", '_xll.other_fn("x")'),
                    ],
                }
            ]
        )
        payload = scan_external_functions(path, {})
        self.assertEqual(
            _call_identities(payload),
            [
                ("函数", "A1", ("_xll.cw_clp",), 1, None),
                ("函数", "A3", ("_xll.cw_map",), 2, None),
                ("函数", "A5", ("_xll.other_fn",), 1, None),
            ],
        )
        self.assertEqual(
            payload["functionCellCounts"],
            {"_xll.cw_clp": 1, "_xll.cw_map": 1, "_xll.other_fn": 1},
        )
        self.assertEqual(
            payload["errorClassification"],
            {"directCall": [], "possibleUpstream": [], "unknownCause": []},
        )

    def test_missing_and_empty_error_evidence_are_distinct(self):
        path = self.build(
            [
                {
                    "name": "证据",
                    "cells": [
                        _cell("A1", '_xll.cw_clp("x")'),
                        _cell("B1", "A1+1"),
                    ],
                }
            ]
        )
        missing = scan_external_functions(path, None)
        self.assertEqual(
            _call_identities(missing),
            [("证据", "A1", ("_xll.cw_clp",), 1, None)],
        )
        self.assertIsNone(missing["errorClassification"])

        empty = scan_external_functions(path, {})
        self.assertEqual(
            _call_identities(empty),
            [("证据", "A1", ("_xll.cw_clp",), 1, None)],
        )
        self.assertEqual(
            empty["errorClassification"],
            {"directCall": [], "possibleUpstream": [], "unknownCause": []},
        )

    def test_combined_preflights_match_the_two_separate_scans(self):
        path = self.build(
            [
                {
                    "name": "汇总 表",
                    "cells": [
                        _cell("A1", '=IF(A1=1,1,””)'),
                        _cell("B1", '_xll.cw_clp("clp13")'),
                        _cell("C1", '=IF(B1=1,1,””)'),
                        _cell("D1", '_xll.cw_map("BU:sub",$A$1)'),
                        _cell("E1", "D1+1"),
                    ],
                },
                {
                    "name": "成本!明细 表",
                    "cells": [
                        _cell(
                            "A2",
                            '_xll.cw_clp("clp13")',
                            shared={"ref": "A2:A3", "si": 0},
                        ),
                        _cell("A3", "", shared={"si": 0}),
                        _cell("B2", '=IF(A2=1,1,””)'),
                    ],
                },
            ]
        )
        errors = {
            "汇总 表!B1": "#NAME?",
            "汇总 表!D1": "#NAME?",
            "汇总 表!E1": "#NAME?",
            "成本!明细 表!A2": "#NAME?",
            "成本!明细 表!A3": "#NAME?",
        }
        self.assertEqual(
            scan_preflights(path, errors),
            (scan_quote_issues(path), scan_external_functions(path, errors)),
        )
        self.assertEqual(
            scan_preflights(path),
            (scan_quote_issues(path), scan_external_functions(path, None)),
        )

    def test_preflights_open_archive_once_and_read_each_part_once(self):
        path = self.build(
            [
                {
                    "name": "表 一",
                    "cells": [
                        _cell("A1", '=IF(A1=1,1,””)'),
                        _cell("B1", '_xll.cw_clp("x")'),
                        _cell("C1", "B1+1"),
                    ],
                },
                {
                    "name": "表二",
                    "cells": [_cell("A1", "1+1")],
                },
            ]
        )
        errors = {"表 一!B1": "#NAME?", "表 一!C1": "#NAME?"}
        expected_parts = {
            "_rels/.rels",
            "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels",
        }
        expected_parts.update(part for _, part in _sheet_parts(path))
        original = zipfile.ZipFile
        reads: list[str] = []
        opens = 0

        class CountingZipFile(original):
            def __init__(self, *args, **kwargs):
                nonlocal opens
                opens += 1
                super().__init__(*args, **kwargs)

            def read(self, name, *args, **kwargs):
                reads.append(name)
                return super().read(name, *args, **kwargs)

        for call in (
            lambda: scan_quote_issues(path),
            lambda: scan_external_functions(path, errors),
            lambda: scan_preflights(path, errors),
        ):
            reads.clear()
            opens = 0
            with patch.object(zipfile, "ZipFile", CountingZipFile):
                call()
            self.assertEqual(opens, 1)
            self.assertEqual(len(reads), len(set(reads)))
            self.assertEqual(set(reads), expected_parts)

    def test_subjects_template_includes_external_preflight(self):
        path = self.build(
            [
                {
                    "name": "样本",
                    "cells": [
                        _cell("A1", '_xll.cw_clp("clp13")'),
                        _cell("B1", "A1+1"),
                    ],
                }
            ],
            name="subject.xlsx",
        )
        key, layout = next(
            (key, item)
            for key, item in subject_module.catalog().items()
            if item["name"] == "EA 货币资金（新准则）.xlsx"
        )
        errors = {"样本!A1": "#NAME?", "样本!B1": "#NAME?"}
        before = path.read_bytes()
        with patch.object(subject_module, "identify", return_value=(key[:12], layout)), \
                patch.object(
                    subject_module, "lookup_blank_errors", return_value=errors
                ):
            result, rc = dispatch(
                build_parser().parse_args(
                    ["subjects", "--template", str(path)]
                )
            )
        self.assertEqual(rc, 0)
        self.assertEqual(path.read_bytes(), before)
        preflight = result["externalFunctionPreflight"]
        self.assertEqual(
            _call_identities(preflight),
            [("样本", "A1", ("_xll.cw_clp",), 1, "#NAME?")],
        )
        self.assertEqual(
            [(item["cell"], item["error"]) for item in preflight["errorClassification"]["directCall"]],
            [("A1", "#NAME?")],
        )
        self.assertEqual(
            [(item["cell"], item["error"]) for item in preflight["errorClassification"]["possibleUpstream"]],
            [("B1", "#NAME?")],
        )
        manifest = subject_module._read_acceptance()[0][key]
        self.assertEqual(result["acceptance"]["status"], manifest["status"])

    def test_subjects_catalog_does_not_scan_templates(self):
        with patch.object(
            subject_module, "scan_preflights"
        ) as scanner:
            result, rc = dispatch(build_parser().parse_args(["subjects"]))
        self.assertEqual(rc, 0)
        scanner.assert_not_called()
        self.assertNotIn("externalFunctionPreflight", result)

    def test_committed_evidence_matches_catalog_errors_and_report(self):
        root = Path(__file__).resolve().parents[1]
        evidence = json.loads(
            (root / "docs/external-function-evidence.json").read_text("utf8")
        )
        catalog = subject_module.catalog()
        blank_errors = json.loads(
            (root / "workpaper_quickfill/blank_errors.json").read_text("utf8")
        )
        summary = evidence["summary"]
        self.assertEqual(summary["catalogVersions"], 130)
        self.assertEqual(summary["templatesRead"], 130)
        self.assertEqual(summary["directCallVersions"], 17)
        self.assertEqual(summary["directCallCells"], 43)
        self.assertEqual(summary["directCallCellsInNewErrors"], 43)
        self.assertEqual(
            summary["directCallFunctionCellCounts"],
            {
                "_xll.cw_clp": 18,
                "_xll.cw_mapdesc": 10,
                "_xll.cw_lsdesc": 6,
                "_xll.cw_act": 3,
                "_xll.cw_actdesc": 3,
                "_xll.cw_map": 3,
            },
        )
        self.assertEqual(summary["newErrorVersions"], 17)
        self.assertEqual(summary["newErrorCells"], 85)
        self.assertEqual(summary["newErrorTypes"], {"#NAME?": 80, "#N/A": 5})
        self.assertEqual(
            summary["newErrorClassification"],
            {"directCall": 43, "possibleUpstream": 42, "unknownCause": 0},
        )
        self.assertEqual(
            summary["allKnownErrors"],
            {
                "versions": 114,
                "cells": 1174,
                "classification": {
                    "directCall": 43,
                    "possibleUpstream": 42,
                    "unknownCause": 1089,
                },
            },
        )
        root_scan = evidence["rootScan"]
        self.assertEqual(root_scan["workbookFiles"], 213)
        self.assertEqual(root_scan["registeredTemplateFiles"], 130)
        self.assertEqual(root_scan["unregisteredWorkbookFiles"], 83)
        self.assertEqual(root_scan["filesWithDirectCalls"], 24)
        self.assertEqual(root_scan["directCallCells"], 4756)
        self.assertEqual(
            root_scan["registered"],
            {"filesWithDirectCalls": 17, "directCallCells": 43},
        )
        self.assertEqual(
            root_scan["unregistered"]["functionCellCounts"],
            {
                "_xll.cw_map": 4551,
                "_xll.cw_clp": 94,
                "_xll.cw_entdesc": 42,
                "_xll.cw_act": 18,
                "_xll.cw_field": 6,
                "_xll.cw_sdate_field": 6,
                "_xll.cw_lsdesc": 2,
            },
        )
        self.assertEqual(
            root_scan["unregistered"]["filesWithDirectCalls"], 7
        )
        self.assertEqual(root_scan["unregistered"]["directCallCells"], 4713)
        self.assertEqual(
            sum(row["directCallCells"] for row in root_scan["unregistered"]["files"]),
            4713,
        )
        self.assertEqual(len(evidence["versions"]), 17)
        seen_errors = 0
        for record in evidence["versions"]:
            key = record["sha256"]
            self.assertEqual(catalog[key]["code"], record["code"])
            self.assertEqual(catalog[key]["name"], record["name"])
            self.assertEqual(record["templateId"], key[:12])
            entries = record["newErrors"]
            self.assertEqual(record["newErrorCount"], len(entries))
            categories = {
                name: sum(1 for entry in entries if entry["category"] == name)
                for name in ("directCall", "possibleUpstream", "unknownCause")
            }
            self.assertEqual(categories, record["classificationCounts"])
            self.assertEqual(record["directCallCount"], len(record["calls"]))
            error_types = {}
            for entry in entries:
                address = f"{entry['sheet']}!{entry['cell']}"
                self.assertEqual(blank_errors[key][address], entry["error"])
                error_types[entry["error"]] = error_types.get(entry["error"], 0) + 1
                if entry["category"] == "directCall":
                    self.assertTrue(entry["functions"])
                elif entry["category"] == "possibleUpstream":
                    self.assertTrue(entry["rootDirectCalls"])
                else:
                    self.assertNotIn("functions", entry)
                    self.assertNotIn("rootDirectCalls", entry)
                seen_errors += 1
            self.assertEqual(error_types, record["newErrorTypes"])
        self.assertEqual(seen_errors, 85)
        self.assertEqual(
            (root / "docs/external-function-review.md").read_text("utf8"),
            render_report(evidence),
        )


if __name__ == "__main__":
    unittest.main()
