"""Synthetic regressions for the read-only draft-subject CLI."""

from __future__ import annotations

import hashlib
import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from test_batch_fill import LAYOUT, TEMPLATE_ID, _subject_fixture
from workpaper_quickfill.cli import main as cli_main


def _sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _run(fixture, *balances, source_sheet=None, layout=LAYOUT, profile_out=None):
    args = ["draft-subject", "--template", str(fixture["template"]),
            "--data", str(fixture["data"]), "--compact"]
    for balance in balances:
        args += ["--balance", balance]
    if source_sheet is not None:
        args += ["--source-sheet", source_sheet]
    if profile_out is not None:
        args += ["--profile-out", str(profile_out)]
    out = io.StringIO()
    with patch("workpaper_quickfill.subjects.identify",
               return_value=(TEMPLATE_ID, layout)), redirect_stdout(out):
        code = cli_main(args)
    return code, out.getvalue()


def _mutate(path, change):
    book = load_workbook(path)
    try:
        change(book)
        book.save(path)
    finally:
        book.close()


class DraftSubjectTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.fixture = _subject_fixture(Path(self._tmp.name) / "case")

    def tearDown(self):
        self._tmp.cleanup()

    def _rejected(self, fixture, *balances):
        code, text = _run(fixture, *balances)
        self.assertEqual(code, 2, text)
        payload = json.loads(text)
        self.assertIs(payload.get("passed"), False)
        failures = payload.get("failures")
        self.assertIsInstance(failures, list)
        self.assertTrue(failures)
        profile = payload.get("profile")
        self.assertFalse(isinstance(profile, dict) and profile.get("entries"))

    def test_unique_balance_table_profile_and_sources_are_untouched(self):
        originals = {name: _sha(self.fixture[name]) for name in ("template", "data")}
        code, text = _run(self.fixture, "明细表!6=2221")
        self.assertEqual(code, 0, text)
        self.assertEqual(text.count("\n"), 1)
        payload = json.loads(text)
        self.assertIs(payload["passed"], True)
        profile = payload["profile"]
        self.assertEqual(
            (profile["kind"], profile["templateId"], profile["subject"],
             profile["source"]["sheet"]),
            ("subject", TEMPLATE_ID, LAYOUT["code"], "Sheet"),
        )
        entry = profile["entries"][0]
        self.assertEqual(
            (entry["sheet"], entry["row"], entry["balance"]["code"],
             entry["balance"]["name"]),
            ("明细表", 6, "2221", "应交税费"),
        )
        self.assertLessEqual(set(entry["balance"]), {"code", "name", "aux"})
        self.assertNotIn("verify", profile)
        self.assertNotIn("confirm", profile)
        dumped = json.dumps(profile, ensure_ascii=False)
        for amount in ("30", "40", "100", "110", "10000", "11000"):
            self.assertNotIn(amount, dumped)
        self.assertEqual(
            originals,
            {name: _sha(self.fixture[name]) for name in ("template", "data")},
        )

    def test_repeated_balance_flags_draft_multiple_entries(self):
        _mutate(self.fixture["data"], lambda book: book["Sheet"].append(
            [2222, "应交税费-附加", None, "人民币", None, 20, 5, 5, None, 20]))
        layout = {**LAYOUT, "tables": {**LAYOUT["tables"], "明细表": {
            **LAYOUT["tables"]["明细表"], "ranges": [[6, 7, "B,C,D,E", "CDEF贷"]]}}}
        code, text = _run(
            self.fixture, "明细表!6=2221", "明细表!7=2222", layout=layout)
        self.assertEqual(code, 0, text)
        entries = json.loads(text)["profile"]["entries"]
        self.assertEqual(
            [(e["sheet"], e["row"], e["balance"]["code"], e["balance"]["name"])
             for e in entries],
            [("明细表", 6, "2221", "应交税费"),
             ("明细表", 7, "2222", "应交税费-附加")],
        )

    def test_two_balance_sheets_are_ambiguous_until_source_sheet_is_given(self):
        def add_second(book):
            extra = book.create_sheet("余额表2")
            for row in book["Sheet"].iter_rows(values_only=True):
                extra.append(row)

        _mutate(self.fixture["data"], add_second)
        self._rejected(self.fixture, "明细表!6=2221")
        code, text = _run(self.fixture, "明细表!6=2221", source_sheet="余额表2")
        self.assertEqual(code, 0, text)
        self.assertEqual(json.loads(text)["profile"]["source"]["sheet"], "余额表2")

    def test_invalid_drafts_exit_two_without_executable_profile(self):
        root = Path(self._tmp.name)
        duplicate = _subject_fixture(root / "duplicate")
        _mutate(duplicate["data"], lambda book: book["Sheet"].append(
            [2221, "应交税费", None, "人民币", None, 100, 30, 40, None, 110]))
        unbalanced = _subject_fixture(root / "unbalanced")
        _mutate(unbalanced["data"], lambda book: book["Sheet"].cell(3, 10, 120))
        missing = _subject_fixture(root / "missing")
        for fixture, balance in (
            (duplicate, "明细表!6=2221"),
            (missing, "明细表!6=9999"),
            (unbalanced, "明细表!6=2221"),
            (self.fixture, "明细表!7=2221"),
            (self.fixture, "无表!6=2221"),
        ):
            with self.subTest(balance=balance):
                self._rejected(fixture, balance)

    def test_new_profile_is_usable_and_never_overwrites(self):
        from workpaper_quickfill.batch_fill import fill_excel_batch

        dest = Path(self._tmp.name) / "draft.json"
        code, _ = _run(self.fixture, "明细表!7=2221", profile_out=dest)
        self.assertEqual(code, 2)
        self.assertFalse(dest.exists())
        code, result = _run(self.fixture, "明细表!6=2221", profile_out=dest)
        self.assertEqual(code, 0, result)
        self.assertEqual(json.loads(dest.read_text("utf8")), json.loads(result)["profile"])
        with patch("workpaper_quickfill.subjects.identify", return_value=(TEMPLATE_ID, LAYOUT)):
            preview = fill_excel_batch([dict(self.fixture, profile=dest)], dry_run=True)
        self.assertTrue(preview["passed"], preview["results"])
        self.assertEqual(preview["results"][0]["plan"]["cellCount"], 3)
        self.assertFalse(self.fixture["out"].exists())
        dest.write_bytes(b"existing")
        code, result = _run(self.fixture, "明细表!6=2221", profile_out=dest)
        self.assertEqual(code, 2)
        self.assertNotIn("profile", json.loads(result))
        self.assertEqual(dest.read_bytes(), b"existing")

    def test_skip_unrelated_sheet_and_flag_label_mismatch(self):
        _mutate(self.fixture["data"], lambda book: book.create_sheet("封面", 0))
        table = dict(LAYOUT["tables"]["明细表"], labels={"6": "其他科目"})
        layout = dict(LAYOUT, tables={"明细表": table})
        code, text = _run(self.fixture, "明细表!6=2221", layout=layout)
        self.assertEqual(code, 0, text)
        payload = json.loads(text)
        self.assertEqual(payload["sourceRows"], [3])
        self.assertTrue(any("其他科目" in w for w in payload["warnings"]))
        self.assertNotIn("confirm", payload["profile"])

    def test_invalid_mapping_and_formula_name_are_blocked(self):
        self._rejected(self.fixture, "明细表!6")
        self._rejected(self.fixture, "明细表!6=2221", "明细表!7=2221")
        _mutate(self.fixture["data"], lambda book: book.active.cell(3, 2, "=SECRET()"))
        code, result = _run(self.fixture, "明细表!6=2221")
        self.assertEqual(code, 2)
        self.assertNotIn("SECRET", result)


if __name__ == "__main__":
    unittest.main()
