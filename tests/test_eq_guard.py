"""Safety checks for EQ source reconciliation, using only synthetic workbooks."""

import hashlib
import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

from openpyxl import load_workbook

from test_check_eq import _build_cards, _build_statement, _build_workpaper
from workpaper_quickfill.cli import main


class EqGuardTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.paths = [Path(temp.name) / name for name in ("cards.xlsx", "wp.xlsx", "report.xlsx")]
        _build_cards(self.paths[0])
        _build_workpaper(self.paths[1])
        _build_statement(self.paths[2])

    def check(self, index, updates, sheet=0, *, ok=False):
        book = load_workbook(self.paths[index])
        try:
            for addr, value in updates.items():
                book.worksheets[sheet][addr] = value
            book.save(self.paths[index])
        finally:
            book.close()

        def hashes():
            return [hashlib.sha256(p.read_bytes()).digest() for p in self.paths]

        before = hashes()
        out = io.StringIO()
        with redirect_stdout(out):
            code = main(["check-eq", "--cards", str(self.paths[0]), "--workpaper", str(self.paths[1]),
                         "--statement", str(self.paths[2]), "--period-end", "2025-12-31"])
        self.assertEqual(hashes(), before)
        self.assertEqual(code, 0 if ok else 2, out.getvalue())
        for secret in ("主体甲", "合成设备", "SECRET", self.paths[0].name):
            self.assertNotIn(secret, out.getvalue())
        result = json.loads(out.getvalue())
        self.assertEqual(result["passed"], ok)
        self.assertFalse(result["deliveryVerified"])
        return result

    def test_swapped_card_values_with_unchanged_totals(self):
        self.check(0, {"E3": 50, "F3": 10, "I3": 40, "E4": 100, "F4": 20, "I4": 80})

    def test_partial_reduction_not_a_disposal(self):
        self.check(0, {"B4": "099"})

    def test_adjustment_net_and_missing_cache(self):
        self.check(1, {"X6": 1})
        self.check(1, {"X6": 0, "AG6": "=AD6-AE6-AF6"})

    def test_summary_movements_and_identity(self):
        self.check(1, {"D14": 10, "E14": 30}, sheet=1)
        _build_workpaper(self.paths[1])
        self.check(2, {"B2": "编制单位:SECRET"})

    def test_id_integrity_and_cross_project_categories(self):
        result = self.check(0, {"D3": "专用设备"}, ok=True)
        self.assertEqual(result["stats"]["categoryDifferences"], 1)
        self.check(0, {"B3": 1})

    def test_card_and_detail_totals(self):
        self.check(0, {"E6": 150.01})
        _build_cards(self.paths[0])
        self.check(1, {"O9": 149.99})
