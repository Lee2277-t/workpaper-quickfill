"""Synthetic regression tests for the draft-batch CLI."""

from __future__ import annotations

import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook
from openpyxl.worksheet._read_only import ReadOnlyWorksheet

from test_batch_fill import LAYOUT, TEMPLATE_ID, _subject_fixture
from test_draft_journal import LAYOUT as JOURNAL_LAYOUT, _make_journal_book
from workpaper_quickfill.cli import main as cli_main


def _invoke(*args: str) -> tuple[int, dict]:
    out = io.StringIO()
    with patch("workpaper_quickfill.subjects.identify", side_effect=_identify), redirect_stdout(out):
        code = cli_main(list(args))
    return code, json.loads(out.getvalue())


def _identify(template):
    layout = JOURNAL_LAYOUT if Path(template).parent.name == "jrn" else LAYOUT
    return TEMPLATE_ID, layout


def _run(manifest: Path, out_dir: Path) -> tuple[int, dict]:
    return _invoke("draft-batch", "--manifest", str(manifest), "--out-dir", str(out_dir), "--compact")


def _write_manifest(path: Path, jobs: list[dict]) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({"jobs": jobs}, ensure_ascii=False), encoding="utf-8")
    return path


class DraftBatchTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_multi_job_success_relative_paths_and_no_workbooks_written(self) -> None:
        req_dir = self.root / "req"
        bal = _subject_fixture(req_dir / "bal")
        jrn = _subject_fixture(req_dir / "jrn")
        _make_journal_book(jrn["data"])
        book = load_workbook(jrn["template"])
        book.create_sheet("目录")
        book["明细表"]["F6"] = "=C6"
        book.save(jrn["template"])
        book.close()
        manifest = _write_manifest(req_dir / "request.json", [
            {"template": "bal/template.xlsx", "data": "bal/data.xlsx",
             "out": "../deliver/bal.xlsx", "sourceSheet": "Sheet", "balance": ["明细表!6=2221"]},
            {"template": "jrn/template.xlsx", "data": "jrn/data.xlsx",
             "out": "../deliver/jrn.xlsx", "journal": ["明细表!6=贷:600101"], "periodEnd": "2026-12-31"},
        ])

        out_dir = self.root / "bundle"
        code, payload = _run(manifest, out_dir)
        self.assertEqual(code, 0, payload)
        self.assertIs(payload.get("passed"), True)

        jobs = json.loads((out_dir / "jobs.json").read_text(encoding="utf-8"))["jobs"]
        self.assertEqual(len(jobs), 2)
        expected_outs = [(self.root / "deliver" / "bal.xlsx").resolve(), (self.root / "deliver" / "jrn.xlsx").resolve()]
        for job, exp_out in zip(jobs, expected_outs):
            self.assertTrue(Path(job["template"]).is_file())
            self.assertTrue(Path(job["data"]).is_file())
            self.assertEqual(Path(job["out"]).resolve(), exp_out)
            self.assertFalse(exp_out.exists())
            profile = json.loads((out_dir / job["profile"]).read_text(encoding="utf-8"))
            self.assertNotIn("confirm", profile)
            self.assertNotIn("verify", profile)
        self.assertEqual(Path(jobs[0]["data"]).resolve(), bal["data"].resolve())
        self.assertEqual(Path(jobs[1]["data"]).resolve(), jrn["data"].resolve())

        code, summary = _invoke("fill-batch", "--manifest", str(out_dir / "jobs.json"),
                                "--dry-run", "--summary")
        self.assertEqual(code, 0, summary)
        self.assertTrue(summary["passed"])
        self.assertEqual((summary["passedCount"], summary["excelBatchCalls"]), (2, 0))
        self.assertFalse(any(p.exists() for p in expected_outs))

    def test_shared_ledger_parsed_once(self) -> None:
        bal = _subject_fixture(self.root / "bal")
        jobs = [{"template": str(bal["template"]), "data": str(bal["data"]),
                 "out": f"out/{i}.xlsx", "balance": ["明细表!6=2221"]} for i in range(3)]
        manifest = _write_manifest(self.root / "request.json", jobs)
        read = ReadOnlyWorksheet.iter_rows
        with patch.object(ReadOnlyWorksheet, "iter_rows", autospec=True, side_effect=read) as spy:
            code, payload = _run(manifest, self.root / "bundle")
        self.assertEqual(code, 0, payload)
        self.assertEqual(spy.call_count, 1)

    def test_invalid_request_and_corrupt_ledger(self) -> None:
        bal = _subject_fixture(self.root / "bal")
        job = {"template": str(bal["template"]), "data": str(bal["data"]),
               "out": "new.xlsx", "balance": ["明细表!6=2221"]}
        broken = self.root / "broken.xlsx"
        broken.write_bytes(b"invalid")
        for change in ({"verify": {}}, {"confirm": {}}, {"out": job["data"]},
                       {"journal": ["明细表!6=贷:600101"]}, {"data": str(broken)}):
            with self.subTest(change=change):
                manifest = _write_manifest(self.root / "request.json", [{**job, **change}])
                code, payload = _run(manifest, self.root / "bundle")
                self.assertEqual(code, 2, payload)
                self.assertEqual(payload["command"], "draft-batch")
                self.assertFalse((self.root / "bundle").exists())
                if "data" in change:
                    self.assertEqual(payload["failures"][0]["index"], 0)

    def test_duplicate_out_rejected(self) -> None:
        bal = _subject_fixture(self.root / "bal")
        job = {"template": str(bal["template"]), "data": str(bal["data"]),
               "out": "out/dup.xlsx", "balance": ["明细表!6=2221"]}
        manifest = _write_manifest(self.root / "request.json", [job, dict(job)])
        out_dir = self.root / "bundle"
        code, payload = _run(manifest, out_dir)
        self.assertEqual(code, 2)
        self.assertIs(payload.get("passed"), False)
        self.assertTrue(payload.get("failures"))
        self.assertFalse(out_dir.exists())

    def test_invalid_job_does_not_publish_partial_bundle(self) -> None:
        bal = _subject_fixture(self.root / "bal")
        manifest = _write_manifest(self.root / "request.json", [
            {"template": str(bal["template"]), "data": str(bal["data"]),
             "out": "out/ok.xlsx", "balance": ["明细表!6=2221"]},
            {"template": str(bal["template"]), "data": str(bal["data"]),
             "out": "out/bad.xlsx", "balance": ["明细表!0=9999"]},
        ])
        out_dir = self.root / "bundle"
        code, payload = _run(manifest, out_dir)
        self.assertEqual(code, 2)
        self.assertIs(payload.get("passed"), False)
        self.assertTrue(payload.get("failures"))
        self.assertFalse(out_dir.exists())

    def test_existing_out_dir_protected(self) -> None:
        bal = _subject_fixture(self.root / "bal")
        manifest = _write_manifest(self.root / "request.json", [
            {"template": str(bal["template"]), "data": str(bal["data"]),
             "out": "out/a.xlsx", "balance": ["明细表!6=2221"]},
        ])
        out_dir = self.root / "existing"
        out_dir.mkdir()
        sentinel = out_dir / "keep.txt"
        sentinel.write_text("keep", encoding="utf-8")

        code, payload = _run(manifest, out_dir)
        self.assertEqual(code, 2)
        self.assertIs(payload.get("passed"), False)
        self.assertTrue(payload.get("failures"))
        self.assertEqual(sentinel.read_text(encoding="utf-8"), "keep")
        self.assertFalse((out_dir / "jobs.json").exists())


if __name__ == "__main__":
    unittest.main()
