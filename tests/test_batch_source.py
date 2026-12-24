"""Synthetic dry-run regressions for shared subject sources in a batch."""

from __future__ import annotations

import json
import os
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet._read_only import ReadOnlyWorksheet

from test_batch_fill import LAYOUT, TEMPLATE_ID, _subject_fixture
from workpaper_quickfill.batch_fill import fill_excel_batch
from workpaper_quickfill.batch_source import BatchLedgers
from workpaper_quickfill.errors import _FillError
from workpaper_quickfill.subjects import journals


def _run(fixtures):
    with patch(
        "workpaper_quickfill.subjects.identify",
        return_value=(TEMPLATE_ID, LAYOUT),
    ):
        return fill_excel_batch(fixtures, dry_run=True)


class BatchSourceTests(unittest.TestCase):
    def test_same_size_replacement_and_period_recheck_within_batch(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "journal.xlsx"
            book = Workbook()
            book.active.append(["月", "日", "", "", "摘要", "科目编码", "科目名称",
                                "", "", "原币", "本币", "原币", "本币"])
            book.active.append([2, 1, "", "", "测试", "5001", "费用", "", "", None, 12])
            cache = BatchLedgers([path, path, path])

            def read(end):
                source, rows = cache.source(path)
                reader = load_workbook(source, read_only=True)
                try:
                    return journals(rows(reader.active, 13), {"5001"}, end)[0]["5001"]
                finally:
                    reader.close()

            # Pad both ZIPs to the same size and restore the original timestamp.
            book.save(path)
            stamp = path.stat().st_mtime_ns
            size = path.stat().st_size + 1024
            for value in (12, 23):
                book.active["K2"] = value
                book.save(path)
                with path.open("ab") as handle:
                    handle.truncate(size)
                os.utime(path, ns=(stamp, stamp))
                self.assertEqual(read(date(2026, 2, 28)), value * 100)
                with self.assertRaisesRegex(_FillError, "日期晚于"):
                    read(date(2026, 1, 31))
            book.close()

    def test_incomplete_and_over_budget_streams_are_never_reused(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = _subject_fixture(Path(tmp) / "case")["data"]
            cache = BatchLedgers([path, path])
            source, rows = cache.source(path)
            book = load_workbook(source, read_only=True)
            try:
                iterator = rows(book.active, 10)
                next(iterator)
                iterator.close()
                self.assertFalse(cache.cache)
                cache.remaining = 1
                expected = list(book.active.iter_rows(max_col=10, values_only=True))
                self.assertEqual(list(rows(book.active, 10)), expected)
                self.assertFalse(cache.cache)
            finally:
                book.close()

    def test_shared_source_is_traversed_once(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            first = _subject_fixture(root / "first")
            second = _subject_fixture(root / "second")
            second["data"] = first["data"]
            traversed = []
            original = ReadOnlyWorksheet.iter_rows

            def counting(worksheet, *args, **kwargs):
                if worksheet.title == "Sheet":
                    traversed.append(worksheet.title)
                return original(worksheet, *args, **kwargs)

            with patch.object(ReadOnlyWorksheet, "iter_rows", counting):
                payload = _run([first, second])

            self.assertTrue(payload["passed"], payload["results"])
            self.assertEqual(payload["total"], 2)
            self.assertEqual(payload["passedCount"], 2)
            self.assertEqual(len(traversed), 1)

    def test_bad_name_fails_only_its_job_and_plan_matches_single(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            good = _subject_fixture(root / "good")
            bad = _subject_fixture(root / "bad")
            bad["data"] = good["data"]
            profile = json.loads(bad["profile"].read_text(encoding="utf-8"))
            profile["entries"][0]["balance"]["name"] = "错误科目"
            bad["profile"].write_text(
                json.dumps(profile, ensure_ascii=False), encoding="utf-8"
            )

            single = _run([good])["results"][0]
            payload = _run([bad, good])

            self.assertFalse(payload["passed"])
            self.assertEqual(payload["exitCode"], 2)
            self.assertEqual(payload["passedCount"], 1)
            self.assertEqual(payload["failedCount"], 1)
            failed, passed = payload["results"]
            self.assertFalse(failed["passed"])
            self.assertEqual(
                {item["type"] for item in failed["failures"]},
                {"subject_invalid"},
            )
            self.assertTrue(passed["passed"], passed["failures"])
            self.assertEqual(passed["plan"], single["plan"])
            self.assertEqual(passed["plan"]["cellCount"], 3)
            self.assertFalse(good["out"].exists())
            self.assertFalse(bad["out"].exists())

    def test_changed_source_is_not_read_from_stale_cache(self):
        with tempfile.TemporaryDirectory() as tmp:
            fixture = _subject_fixture(Path(tmp) / "case")
            first = _run([fixture])
            self.assertTrue(first["passed"], first["results"])
            self.assertTrue(first["results"][0]["passed"])

            book = load_workbook(fixture["data"])
            try:
                book.active["B3"] = "错误科目"
                book.save(fixture["data"])
            finally:
                book.close()

            second = _run([fixture])
            self.assertFalse(second["passed"])
            result = second["results"][0]
            self.assertFalse(result["passed"])
            self.assertEqual(
                {item["type"] for item in result["failures"]},
                {"subject_invalid"},
            )
