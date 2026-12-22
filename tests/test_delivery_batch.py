"""Check that the additional deliveries match the actual synthetic cases."""

import json
import unittest
from unittest.mock import patch

from scripts import render_subject_status as status
from scripts.run_delivery_batch import (
    BALANCES,
    COMPLETE_BATCH_TEMPLATES,
    FIELDS,
    R3_SUBJECTS,
    fixture,
)


class DeliveryBatchTests(unittest.TestCase):
    def setUp(self):
        self.catalog = json.loads(status.CATALOG_PATH.read_text("utf8"))
        self.coverage = status.read_coverage()
        self.records = json.loads((status.ROOT / status.BATCH_EVIDENCE).read_text("utf8"))

    def test_batch_matches_synthetic_cases(self):
        batch = status.read_batch(self.catalog, self.coverage)
        self.assertEqual(len(batch), COMPLETE_BATCH_TEMPLATES)
        self.assertEqual(len(batch), 22)
        self.assertEqual(len(self.records), 22)
        self.assertEqual(
            set(batch), {record["templateSha256"] for record in self.records}
        )
        self.assertCountEqual(
            [r["code"] for r in batch.values()],
            [*FIELDS, *BALANCES, "I", "EF", "EF", "EG", "EG"],
        )
        self.assertEqual(set(R3_SUBJECTS), {"I", "EF", "EG"})
        for record in batch.values():
            with self.subTest(code=record["code"]):
                book, _, expected, totals = fixture(record["code"])
                book.close()
                self.assertEqual(record["plannedCells"], len(expected))
                self.assertEqual(record["expectedTotals"], len(totals))
                self.assertEqual(record["acceptedErrors"], 0)
                self.assertEqual(record["formulaCount"], record["expectedFormulas"])

    def test_incomplete_or_duplicate_batch_is_rejected(self):
        for records in (self.records[:-1], self.records + self.records[:1]):
            with patch.object(status.json, "loads", return_value=records):
                with self.assertRaises(SystemExit):
                    status.read_batch(self.catalog, self.coverage)

    def test_formula_counts_must_match_independent_source(self):
        self.records[0].update(formulaCount=1, expectedFormulas=1)
        with patch.object(status.json, "loads", return_value=self.records):
            with self.assertRaisesRegex(SystemExit, "formula count"):
                status.read_batch(self.catalog, self.coverage)
