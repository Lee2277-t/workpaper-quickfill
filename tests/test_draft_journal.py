"""Synthetic regressions for draft-subject --journal CLI."""

from __future__ import annotations

import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from workpaper_quickfill.cli import main as cli_main
from workpaper_quickfill.subjects import build_plan

TEMPLATE_ID = "abcdef123456"
LAYOUT = {
    "name": "测试", "code": "HA", "toc": {"periodEnd": "D1"},
    "tables": {"明细表": {"columns": {"B": "项目", "C": "本期发生额"},
                       "ranges": [[6, 7, "B,C", ""]], "labels": {},
                       "journal": {"column": "C", "check": "F", "rows": [6, 7]}}},
}


def _make_journal_book(path: Path, *, bad_header: bool = False, two_sheets: bool = False) -> Path:
    book = Workbook()
    ws = book.active
    ws.title = "序时账"
    top = ["贷方", "贷方", "借方", "借方"] if bad_header else ["借方", "借方", "贷方", "贷方"]
    rows = [
        [""] * 9 + top,
        ["月", "日", "凭证号", "分录号", "摘要", "科目编码", "科目名称", "辅助项", "币种", "原币", "本币", "原币", "本币"],
        [1, 15, "1", 1, "销售收入", "600101", "主营业务收入", "", "人民币", None, None, 20.1, 20.1],
        [1, 16, "2", 1, "其他收入", "600102", "其他业务收入", "", "人民币", None, None, 30.5, 30.5],
        [1, 20, "3", 1, "结转损益", "600101", "主营业务收入", "", "人民币", 20.1, 20.1, None, None],
    ]
    for row in rows:
        ws.append(row)
    if two_sheets:
        extra = book.create_sheet("序时账2")
        for row in rows:
            extra.append(row)
    book.save(path)
    return path


class DraftJournalTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        root = Path(self._tmp.name)
        self.template = root / "template.xlsx"
        tbook = Workbook()
        tbook.active.title = "明细表"
        tbook.active["F6"] = "=C6"
        tbook.save(self.template)
        self.data = _make_journal_book(root / "data.xlsx")

    def _run(self, *journals: str, period_end: str | None = "2026-12-31",
             source_sheet: str | None = None, data: Path | None = None) -> tuple[int, str]:
        args = ["draft-subject", "--template", str(self.template),
                "--data", str(data or self.data), "--compact"]
        for spec in journals:
            args += ["--journal", spec]
        if period_end is not None:
            args += ["--period-end", period_end]
        if source_sheet is not None:
            args += ["--source-sheet", source_sheet]
        out = io.StringIO()
        with patch("workpaper_quickfill.subjects.identify", return_value=(TEMPLATE_ID, LAYOUT)), redirect_stdout(out):
            code = cli_main(args)
        return code, out.getvalue()

    def _assert_rejected(self, *journals: str, **kwargs) -> None:
        code, text = self._run(*journals, **kwargs)
        self.assertEqual(code, 2, text)
        payload = json.loads(text)
        self.assertIs(payload.get("passed"), False)
        self.assertTrue(payload.get("failures"))
        self.assertIsNone(payload.get("profile"))

    def test_unique_source_and_repeatable_journal(self):
        code, text = self._run("明细表!6=贷:600101,600102")
        self.assertEqual(code, 0, text)
        payload = json.loads(text)
        self.assertIs(payload["passed"], True)
        profile = payload["profile"]
        self.assertEqual((profile["kind"], profile["subject"], profile["templateId"]), ("subject", "HA", TEMPLATE_ID))
        self.assertEqual(profile["source"]["sheet"], "序时账")
        self.assertEqual(profile["toc"]["periodEnd"], "2026-12-31")
        self.assertEqual(profile["entries"][0]["journal"], {"direction": "贷", "codes": ["600101", "600102"]})
        self.assertNotIn("verify", profile)
        self.assertNotIn("confirm", profile)
        self.assertEqual(payload["journalStats"], {"records": 2, "closingSkipped": 1, "periodChecked": 3})
        dumped = json.dumps(payload, ensure_ascii=False)
        for forbidden in ("20.1", "30.5", "销售收入", "其他收入", "结转损益"):
            self.assertNotIn(forbidden, dumped)

        code2, text2 = self._run("明细表!6=贷:600101", "明细表!7=贷:600102")
        self.assertEqual(code2, 0, text2)
        self.assertEqual(len(json.loads(text2)["profile"]["entries"]), 2)

    def test_signed_amounts_exclude_closing(self):
        for direction, expected in (("贷", 5060), ("借", -5060)):
            with self.subTest(direction=direction):
                code, text = self._run(f"明细表!6={direction}:600101,600102")
                self.assertEqual(code, 0, text)
                profile = json.loads(text)["profile"]
                with patch("workpaper_quickfill.subjects.identify", return_value=(TEMPLATE_ID, LAYOUT)):
                    plan = build_plan(self.template, self.data, profile, profile["toc"])
                self.assertEqual(plan["totals"], [{"sheet": "明细表", "addr": "F6", "cents": expected}])

    def test_ambiguous_sheets_and_explicit_source_sheet(self):
        ambig = _make_journal_book(Path(self._tmp.name) / "ambig.xlsx", two_sheets=True)
        self._assert_rejected("明细表!6=贷:600101", data=ambig)
        code, text = self._run("明细表!6=贷:600101", source_sheet="序时账2", data=ambig)
        self.assertEqual(code, 0, text)
        self.assertEqual(json.loads(text)["profile"]["source"]["sheet"], "序时账2")

    def test_invalid_journal_drafts(self):
        bad_hdr = _make_journal_book(Path(self._tmp.name) / "bad_hdr.xlsx", bad_header=True)
        cases = [
            ("missing_period_end", "明细表!6=贷:600101", {"period_end": None}),
            ("cross_period", "明细表!6=贷:600101", {"period_end": "2026-01-18"}),
            ("missing_code", "明细表!6=贷:999999", {}),
            ("duplicate_code", "明细表!6=贷:600101,600101", {}),
            ("invalid_direction", "明细表!6=平:600101", {}),
            ("bad_debit_credit_header", "明细表!6=贷:600101", {"data": bad_hdr}),
        ]
        for name, spec, kw in cases:
            with self.subTest(name=name):
                self._assert_rejected(spec, **kw)
