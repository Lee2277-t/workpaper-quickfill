from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from workpaper_quickfill import blank_diagnostics


KEY_A = "a" * 64
KEY_B = "b" * 64
KEY_C = "c" * 64


class BlankDiagnosticsTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.path = Path(temporary.name) / "blank_errors.json"
        guard = patch.object(
            blank_diagnostics, "_errors_path", return_value=self.path
        )
        guard.start()
        self.addCleanup(guard.stop)

    def write_text(self, text: str) -> None:
        self.path.write_text(text, encoding="utf-8")

    def write_data(self, data: object) -> None:
        self.write_text(json.dumps(data, ensure_ascii=False))

    def test_missing_registry_is_unknown_not_clean(self) -> None:
        self.assertFalse(self.path.exists())
        self.assertIsNone(blank_diagnostics.lookup_blank_errors(KEY_A))

    def test_returns_complete_mapping_and_keeps_missing_distinct_from_empty(self) -> None:
        errors = {
            " 表一 !C9": "#NAME?",
            "其他!B1": "#DIV/0!",
            "a!b!D12": "#SPILL!",
            "数据  !$E$3": "#CALC!",
            "小写!b2": "#VALUE!",
        }
        self.write_data({KEY_A: errors, KEY_B: {}})
        before = self.path.read_bytes()

        self.assertEqual(blank_diagnostics.lookup_blank_errors(KEY_A), errors)
        self.assertEqual(blank_diagnostics.lookup_blank_errors(KEY_B), {})
        self.assertIsNone(blank_diagnostics.lookup_blank_errors(KEY_C))
        self.assertEqual(self.path.read_bytes(), before)

    def test_accepts_common_and_dynamic_array_excel_errors(self) -> None:
        values = (
            "#REF!",
            "#VALUE!",
            "#NAME?",
            "#DIV/0!",
            "#NUM!",
            "#N/A",
            "#NULL!",
            "#SPILL!",
            "#CALC!",
        )
        errors = {f"表{index}!A1": value for index, value in enumerate(values, 1)}
        self.write_data({KEY_A: errors})

        self.assertEqual(blank_diagnostics.lookup_blank_errors(KEY_A), errors)

    def test_query_key_must_be_a_full_lowercase_sha256(self) -> None:
        self.write_data({KEY_A: {}})
        for key in (
            KEY_A[:12],
            KEY_A.upper(),
            KEY_A[:-1],
            KEY_A + "0",
            "g" * 64,
            "",
            None,
            123,
            KEY_A.encode("ascii"),
        ):
            with self.subTest(key=key):
                with self.assertRaises(ValueError):
                    blank_diagnostics.lookup_blank_errors(key)

    def test_short_id_is_rejected_even_when_registry_is_missing(self) -> None:
        with self.assertRaises(ValueError):
            blank_diagnostics.lookup_blank_errors(KEY_A[:12])

    def test_rejects_duplicate_json_keys(self) -> None:
        duplicates = (
            '{"' + KEY_A + '": {}, "' + KEY_A + '": {"表!A1": "#REF!"}}',
            '{"' + KEY_A + '": {"表!A1": "#REF!", "表!A1": "#VALUE!"}}',
        )
        for text in duplicates:
            with self.subTest(text=text):
                self.write_text(text)
                with self.assertRaises(ValueError):
                    blank_diagnostics.lookup_blank_errors(KEY_A)

    def test_rejects_malformed_json_and_non_object_shapes(self) -> None:
        for text in ("", "{", "null", "[]", '"errors"', "1"):
            with self.subTest(text=text):
                self.write_text(text)
                with self.assertRaises(ValueError):
                    blank_diagnostics.lookup_blank_errors(KEY_A)
        for errors in ([], None, "errors", 1, True):
            with self.subTest(errors=errors):
                self.write_data({KEY_A: errors})
                with self.assertRaises(ValueError):
                    blank_diagnostics.lookup_blank_errors(KEY_A)

    def test_rejects_invalid_template_keys_in_registry(self) -> None:
        for key in (
            KEY_A[:12],
            KEY_A.upper(),
            KEY_A[:-1],
            KEY_A + "0",
            "z" * 64,
            "",
        ):
            with self.subTest(key=key):
                self.write_data({key: {}})
                with self.assertRaises(ValueError):
                    blank_diagnostics.lookup_blank_errors(KEY_A)

    def test_rejects_invalid_cell_addresses(self) -> None:
        for address in (
            "表!A0",
            "表!A1048577",
            "表!XFE1",
            "表!A1:B2",
            "表!A",
            "表!1",
            "!A1",
            "   !A1",
            "表",
            "表!",
            "表!A01",
            "表! A1",
            "表!A1 ",
            "表!$A1$",
            "表!A1\n",
        ):
            with self.subTest(address=address):
                self.write_data({KEY_A: {address: "#REF!"}})
                with self.assertRaises(ValueError):
                    blank_diagnostics.lookup_blank_errors(KEY_A)

    def test_rejects_non_error_values(self) -> None:
        for value in (
            "#OOPS!",
            "#name?",
            "#REF",
            "REF!",
            "",
            " #REF! ",
            "错误",
            1,
            None,
            [],
            {},
        ):
            with self.subTest(value=value):
                self.write_data({KEY_A: {"表!A1": value}})
                with self.assertRaises(ValueError):
                    blank_diagnostics.lookup_blank_errors(KEY_A)

    def test_validates_unrelated_registry_entries(self) -> None:
        self.write_data(
            {KEY_A: {}, KEY_B: {"表!A0": "#REF!"}, KEY_C: {}}
        )
        with self.assertRaises(ValueError):
            blank_diagnostics.lookup_blank_errors(KEY_A)
        with self.assertRaises(ValueError):
            blank_diagnostics.lookup_blank_errors("d" * 64)

    def test_reads_at_query_time_and_returns_a_copy(self) -> None:
        self.write_data({KEY_A: {"表!A1": "#REF!"}})
        first = blank_diagnostics.lookup_blank_errors(KEY_A)
        assert first is not None
        first["表!A1"] = "#VALUE!"

        self.write_data({KEY_A: {"表!A2": "#SPILL!"}})
        self.assertEqual(
            blank_diagnostics.lookup_blank_errors(KEY_A),
            {"表!A2": "#SPILL!"},
        )


if __name__ == "__main__":
    unittest.main()
