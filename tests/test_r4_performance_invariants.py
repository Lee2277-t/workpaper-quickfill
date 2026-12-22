"""R4 invariants: lazy imports, read-only sparse reads and cache invalidation."""

from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from contextlib import contextmanager
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from workpaper_quickfill import blank_diagnostics
from workpaper_quickfill import subjects as subject_module
from workpaper_quickfill.errors import _FillError
from workpaper_quickfill.expense_verification import _cached_values


ROOT = Path(__file__).resolve().parents[1]


def _legacy_cached_values(path, locations, data_type):
    """The pre-R4 full-load implementation, used only as an equivalence oracle."""

    result = {}
    book = load_workbook(path, data_only=True, keep_links=False)
    try:
        for location in locations:
            sheet, address = location.rsplit("!", 1)
            if sheet in book.sheetnames and re.fullmatch(
                r"[A-Z]{1,3}[1-9][0-9]*", address
            ):
                cell = book[sheet][address]
                if (
                    cell.data_type == data_type
                    and isinstance(cell.value, str)
                    and cell.value
                ):
                    result[location] = cell.value
    finally:
        book.close()
    return result


def _rewrite_sheet_data(path: Path, sheets: dict[str, str]) -> None:
    """Replace worksheet XML for a crafted workbook without touching other parts."""

    tmp = path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(path) as source, zipfile.ZipFile(
        tmp, "w", zipfile.ZIP_DEFLATED
    ) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            name = Path(item.filename).name
            if name in sheets:
                text = data.decode("utf-8")
                start = text.index("<sheetData>")
                end = text.index("</sheetData>") + len("</sheetData>")
                text = text[:start] + sheets[name] + text[end:]
                data = text.encode("utf-8")
            target.writestr(item, data)
    os.replace(tmp, path)


def _touch_newer(path: Path, seconds: int = 2) -> None:
    stat = path.stat()
    os.utime(
        path,
        ns=(stat.st_atime_ns, stat.st_mtime_ns + seconds * 1_000_000_000),
    )


class LazyImportTests(unittest.TestCase):
    def test_subjects_directory_cli_does_not_import_openpyxl_or_fill_modules(self):
        script = """
import contextlib
import io
import json
import runpy
import sys

sys.argv = ["quickfill.py", "subjects", "--compact"]
buffer = io.StringIO()
with contextlib.redirect_stdout(buffer):
    try:
        runpy.run_path("quickfill.py", run_name="__main__")
    except SystemExit as exc:
        code = exc.code
    else:
        code = 0
heavy = [
    name for name in (
        "openpyxl",
        "workpaper_quickfill.excel_common",
        "workpaper_quickfill.external_functions",
        "workpaper_quickfill.quote_preflight",
        "workpaper_quickfill.excel_daemon",
        "workpaper_quickfill.excel_fill",
        "workpaper_quickfill.expense_fill",
        "workpaper_quickfill.batch_fill",
        "workpaper_quickfill.word_fill",
        "workpaper_quickfill.preflight_signoff",
        "workpaper_quickfill.quote_repair",
    ) if name in sys.modules
]
print(json.dumps({
    "code": code,
    "heavy": heavy,
    "payload": json.loads(buffer.getvalue()),
}))
"""
        env = dict(os.environ)
        env.update(PYTHONUTF8="1", PYTHONIOENCODING="utf-8")
        completed = subprocess.run(
            [sys.executable, "-B", "-c", script],
            cwd=ROOT,
            capture_output=True,
            text=True,
            encoding="utf-8",
            env=env,
            timeout=60,
        )
        self.assertEqual(completed.returncode, 0, completed.stderr)
        summary = json.loads(completed.stdout)
        self.assertEqual(summary["code"], 0)
        self.assertEqual(summary["heavy"], [])
        self.assertEqual(summary["payload"]["command"], "subjects")
        self.assertEqual(summary["payload"]["acceptance"]["total"], 130)


class CachedValuesEquivalenceTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.path = self.root / "crafted.xlsx"
        workbook = Workbook()
        first = workbook.active
        first.title = "表 "
        second = workbook.create_sheet("数据")
        first["A1"] = "dummy"
        second["A1"] = "dummy"
        workbook.save(self.path)
        trailing_sheet = (
            '<sheetData>'
            '<row r="1">'
            '<c r="A1" t="inlineStr"><is><t>普通字符串</t></is></c>'
            '<c r="B1" t="str"><f>CONCAT("a","b")</f><v>公式缓存串</v></c>'
            '<c r="C1" t="e"><v>#REF!</v></c>'
            '<c r="D1" t="e"><f>NOSUCH()</f><v>#NAME?</v></c>'
            '</row>'
            '<row r="2">'
            '<c r="A2" t="e"><f>1/0</f><v>#DIV/0!</v></c>'
            '<c r="B2"/>'
            '<c r="C2" t="str"><f>""</f><v></v></c>'
            '</row>'
            '</sheetData>'
        )
        plain_sheet = (
            '<sheetData>'
            '<row r="1"><c r="A1" t="inlineStr"><is><t>数据串</t></is></c></row>'
            '</sheetData>'
        )
        _rewrite_sheet_data(
            self.path, {"sheet1.xml": trailing_sheet, "sheet2.xml": plain_sheet}
        )
        self.locations = {
            "表 !A1", "表 !B1", "表 !C1", "表 !D1",
            "表 !A2", "表 !B2", "表 !C2", "表 !A3",
            "数据!A1", "不存在!A1", "表 !a1", "表!A1",
        }

    def test_read_only_matches_full_load_for_strings_formulas_errors_and_sheets(self):
        calls = []
        real_load_workbook = load_workbook

        def spy(*args, **kwargs):
            calls.append(dict(kwargs))
            return real_load_workbook(*args, **kwargs)

        with patch("openpyxl.load_workbook", side_effect=spy):
            for data_type in ("s", "e"):
                expected = _legacy_cached_values(self.path, self.locations, data_type)
                actual = _cached_values(self.path, self.locations, data_type)
                self.assertEqual(actual, expected, data_type)
        self.assertTrue(calls)
        self.assertTrue(all(call.get("read_only") is True for call in calls))

    def test_expected_sample_values_are_read_exactly(self):
        self.assertEqual(
            _cached_values(self.path, self.locations, "s"),
            {
                "表 !A1": "普通字符串",
                "表 !B1": "公式缓存串",
                "数据!A1": "数据串",
            },
        )
        self.assertEqual(
            _cached_values(self.path, self.locations, "e"),
            {
                "表 !C1": "#REF!",
                "表 !D1": "#NAME?",
                "表 !A2": "#DIV/0!",
            },
        )


class RegistryCacheTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def test_acceptance_cache_invalidates_and_returns_a_copy(self):
        path = self.root / "acceptance.json"
        key = "a" * 64
        record = {
            "code": "ET",
            "name": "ET 固定资产清理.xlsx",
            "status": "registered",
            "sampleWritten": False,
            "sample": None,
            "fullDelivery": None,
        }
        path.write_text(json.dumps({"templates": {key: record}}, ensure_ascii=False), "utf8")
        with patch.object(subject_module, "_acceptance_path", return_value=path):
            first, loaded = subject_module._read_acceptance()
            self.assertTrue(loaded)
            first[key]["name"] = "MUTATED"
            second, _ = subject_module._read_acceptance()
            self.assertEqual(second[key]["name"], "ET 固定资产清理.xlsx")

            changed = {**record, "name": "ET 更新后.xlsx"}
            path.write_text(
                json.dumps({"templates": {"b" * 64: {**changed, "code": "EY"}}},
                           ensure_ascii=False),
                "utf8",
            )
            _touch_newer(path)
            third, _ = subject_module._read_acceptance()
            self.assertEqual(set(third), {"b" * 64})
            self.assertEqual(third["b" * 64]["name"], "ET 更新后.xlsx")

    def test_blank_errors_cache_invalidates_and_returns_a_copy(self):
        path = self.root / "blank_errors.json"
        path.write_text(
            json.dumps({"a" * 64: {"表 !A1": "#REF!"}}, ensure_ascii=False), "utf8"
        )
        with patch.object(blank_diagnostics, "_errors_path", return_value=path):
            first = blank_diagnostics.lookup_blank_errors("a" * 64)
            self.assertEqual(first, {"表 !A1": "#REF!"})
            first["表 !A1"] = "#NAME?"
            self.assertEqual(
                blank_diagnostics.lookup_blank_errors("a" * 64),
                {"表 !A1": "#REF!"},
            )

            path.write_text(
                json.dumps({"a" * 64: {"表 !A2": "#SPILL!"}}, ensure_ascii=False),
                "utf8",
            )
            _touch_newer(path)
            self.assertEqual(
                blank_diagnostics.lookup_blank_errors("a" * 64),
                {"表 !A2": "#SPILL!"},
            )

    def test_guidance_cache_invalidates_and_returns_a_copy(self):
        path = self.root / "subject_sources.json"
        path.write_text(json.dumps({"ET": {"note": "旧"}}, ensure_ascii=False), "utf8")
        with patch.object(subject_module, "_guidance_path", return_value=path):
            first = subject_module._read_guidance()
            self.assertEqual(first, {"ET": {"note": "旧"}})
            first["ET"]["note"] = "MUTATED"
            self.assertEqual(subject_module._read_guidance(), {"ET": {"note": "旧"}})

            path.write_text(json.dumps({"ET": {"note": "新"}}, ensure_ascii=False), "utf8")
            _touch_newer(path)
            self.assertEqual(subject_module._read_guidance(), {"ET": {"note": "新"}})

    def test_repaired_alias_cache_invalidates_and_returns_a_copy(self):
        path = self.root / "repaired_quote_aliases.json"
        first_key, second_key, original_key = "a" * 64, "b" * 64, "c" * 64

        def write(keys):
            path.write_text(
                json.dumps(
                    {
                        "aliases": {
                            key: {"originalSha256": original_key} for key in keys
                        }
                    }
                ),
                "utf8",
            )

        with patch.object(
            subject_module, "_repaired_aliases_path", return_value=path
        ):
            write([first_key])
            first = subject_module.repaired_quote_aliases()
            self.assertEqual(set(first), {first_key})
            first[first_key]["originalSha256"] = "MUTATED"
            self.assertEqual(
                subject_module.repaired_quote_aliases()[first_key]["originalSha256"],
                original_key,
            )

            write([second_key])
            _touch_newer(path)
            self.assertEqual(
                subject_module.repaired_quote_aliases(),
                {second_key: {"originalSha256": original_key}},
            )

            path.unlink()
            self.assertEqual(subject_module.repaired_quote_aliases(), {})


@contextmanager
def _count_sha256():
    """Count every hashlib.sha256 call made while the context is active."""

    real_sha256 = hashlib.sha256
    calls = []

    def spy(*args, **kwargs):
        calls.append(args)
        return real_sha256(*args, **kwargs)

    with patch.object(subject_module.hashlib, "sha256", side_effect=spy):
        yield calls


def _write_synthetic_workbook(path: Path, marker: str = "a") -> None:
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.active["A1"] = marker
    workbook.save(path)


def _digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class SubjectDescribeSingleHashTests(unittest.TestCase):
    """describe() must hash a template file once, and never cache that hash."""

    LAYOUT = {
        "code": "EA",
        "name": "合成模板.xlsx",
        "tables": {},
        "toc": {},
    }

    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def _common_patches(self, catalog, aliases):
        return (
            patch.object(subject_module, "catalog", return_value=catalog),
            patch.object(
                subject_module, "repaired_quote_aliases", return_value=aliases
            ),
            patch.object(subject_module, "scan_preflights", return_value=([], {})),
            patch.object(subject_module, "lookup_blank_errors", return_value={}),
            patch.object(subject_module, "_read_guidance", return_value={"EA": {}}),
        )

    def _run_describe(self, path: Path, catalog, aliases):
        catalog_patch, alias_patch, scan_patch, blank_patch, guidance_patch = (
            self._common_patches(catalog, aliases)
        )
        with catalog_patch, alias_patch, scan_patch, blank_patch, guidance_patch:
            with _count_sha256() as calls:
                described = subject_module.describe(str(path))
        return described, calls

    def test_registered_original_describe_hashes_template_once(self):
        template = self.root / "original.xlsx"
        _write_synthetic_workbook(template)
        original_sha = _digest(template)

        described, calls = self._run_describe(
            template, {original_sha: self.LAYOUT}, {}
        )

        self.assertEqual(len(calls), 1)
        self.assertEqual(described["templateId"], original_sha[:12])
        self.assertNotIn("quoteRepairedCopy", described)
        self.assertNotIn("repairedCopySha256", described)
        self.assertNotIn("repairedQuoteLocations", described)

    def test_registered_repaired_copy_describe_hashes_template_once(self):
        original = self.root / "original.xlsx"
        repaired = self.root / "repaired.xlsx"
        _write_synthetic_workbook(original, "original")
        _write_synthetic_workbook(repaired, "repaired")
        original_sha = _digest(original)
        repaired_sha = _digest(repaired)
        self.assertNotEqual(original_sha, repaired_sha)
        aliases = {
            repaired_sha: {
                "originalSha256": original_sha,
                "originalTemplateId": original_sha[:12],
                "code": "EA",
                "name": "合成模板.xlsx",
                "repairedLocations": ["Sheet1!A1"],
            }
        }

        described, calls = self._run_describe(
            repaired, {original_sha: self.LAYOUT}, aliases
        )

        self.assertEqual(len(calls), 1)
        self.assertEqual(described["templateId"], original_sha[:12])
        self.assertIs(described["quoteRepairedCopy"], True)
        self.assertEqual(described["repairedCopySha256"], repaired_sha[:12])
        self.assertEqual(described["repairedQuoteLocations"], ["Sheet1!A1"])

    def test_tampered_repaired_copy_is_rejected_even_with_restored_mtime(self):
        original = self.root / "original.xlsx"
        repaired = self.root / "repaired.xlsx"
        _write_synthetic_workbook(original, "original")
        _write_synthetic_workbook(repaired, "repaired")
        original_sha = _digest(original)
        repaired_sha = _digest(repaired)
        aliases = {
            repaired_sha: {
                "originalSha256": original_sha,
                "originalTemplateId": original_sha[:12],
                "code": "EA",
                "name": "合成模板.xlsx",
                "repairedLocations": ["Sheet1!A1"],
            }
        }
        catalog = {original_sha: self.LAYOUT}

        catalog_patch, alias_patch, scan_patch, blank_patch, guidance_patch = (
            self._common_patches(catalog, aliases)
        )
        with catalog_patch, alias_patch, scan_patch, blank_patch, guidance_patch:
            self.assertEqual(
                subject_module.identify(repaired),
                (original_sha[:12], self.LAYOUT),
            )
            self.assertEqual(
                subject_module.describe(str(repaired))["templateId"],
                original_sha[:12],
            )

            before = repaired.stat()
            data = bytearray(repaired.read_bytes())
            data[len(data) // 2] ^= 0x01
            repaired.write_bytes(bytes(data))
            os.utime(
                repaired,
                ns=(before.st_atime_ns, before.st_mtime_ns),
            )
            after = repaired.stat()
            self.assertEqual(after.st_size, before.st_size)
            self.assertEqual(after.st_mtime_ns, before.st_mtime_ns)
            self.assertNotEqual(_digest(repaired), repaired_sha)

            with self.assertRaises(_FillError) as identify_error:
                subject_module.identify(repaired)
            self.assertEqual(
                identify_error.exception.failure_type, "subject_invalid"
            )
            with self.assertRaises(_FillError) as describe_error:
                subject_module.describe(str(repaired))
            self.assertEqual(
                describe_error.exception.failure_type, "subject_invalid"
            )

    def test_monkeypatched_identify_still_describes_synthetic_fixture(self):
        template = self.root / "fixture.xlsx"
        _write_synthetic_workbook(template)
        layout = dict(self.LAYOUT, name="夹具.xlsx")
        synthetic_key = "f" * 64
        aliases = {}

        catalog_patch, alias_patch, scan_patch, blank_patch, guidance_patch = (
            self._common_patches({synthetic_key: layout}, aliases)
        )
        with catalog_patch, alias_patch, scan_patch, blank_patch, guidance_patch:
            with patch.object(
                subject_module,
                "identify",
                return_value=(synthetic_key[:12], layout),
            ) as mocked_identify:
                with _count_sha256() as calls:
                    described = subject_module.describe(str(template))

        mocked_identify.assert_called_once_with(template)
        self.assertEqual(len(calls), 1)
        self.assertEqual(described["templateId"], synthetic_key[:12])
        self.assertEqual(described["name"], "夹具.xlsx")
        self.assertNotIn("quoteRepairedCopy", described)


if __name__ == "__main__":
    unittest.main()
