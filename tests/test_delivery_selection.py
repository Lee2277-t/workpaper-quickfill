"""Selection behavior of the delivery batch runner, without running Excel."""

import io
import json
import unittest
from collections import Counter
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from scripts import run_delivery_batch as batch


def valid_record(key, layout):
    """A complete, valid record so the real delivery gate still runs."""
    return {
        "templateSha256": key,
        "code": layout["code"],
        "attempted": True,
        "passed": True,
        "exitCode": 0,
        "plannedCells": 1,
        "writtenCells": 1,
        "verifiedCells": 1,
        "expectedTotals": 0,
        "verifiedTotals": 0,
        "formulaCount": 1,
        "expectedFormulas": 1,
        "unchangedPlaceholders": 0,
        "acceptedErrors": 0,
        "outputExists": True,
        "oraclePassed": True,
        "checks": {
            "formulaPreservation": True,
            "sumRanges": True,
            "excelErrors": True,
            "effective": True,
        },
        "failures": [],
    }


class DeliverySelectionTests(unittest.TestCase):
    def run_main(self, argv, calls):
        def fake_run(key, layout, folder, coverage, *, diagnostics):
            self.assertEqual(diagnostics, "--codes" in argv)
            calls.append(layout["code"])
            return valid_record(key, layout)

        with patch.object(batch, "run", side_effect=fake_run), patch.object(
            batch, "read_coverage", return_value={}
        ), redirect_stdout(io.StringIO()):
            return batch.main(argv)

    def test_default_keeps_all_templates_and_batch_evidence(self):
        catalog = batch.catalog()
        selected = {*batch.FIELDS, *batch.BALANCES, *batch.R3_SUBJECTS}
        templates = sorted(
            (key, layout)
            for key, layout in catalog.items()
            if layout["code"] in selected
        )
        self.assertEqual(len(templates), batch.COMPLETE_BATCH_TEMPLATES)
        self.assertEqual(len(templates), 22)
        self.assertEqual(len(selected), 20)
        expected = sorted(layout["code"] for _, layout in templates)
        code_counts = Counter(layout["code"] for _, layout in templates)
        expected_names = sorted(
            [
                *(f"{layout['code']}.json"
                  if code_counts[layout["code"]] == 1
                  else f"{layout['code']}-{key[:12]}.json"
                  for key, layout in templates),
                "delivery-batch.json",
            ]
        )
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "out"
            calls = []
            self.run_main(["--out", str(out)], calls)

            self.assertCountEqual(calls, expected)
            names = sorted(path.name for path in out.iterdir())
            self.assertEqual(names, expected_names)
            self.assertNotIn("delivery-selection.json", names)

            records = json.loads((out / "delivery-batch.json").read_text("utf8"))
            self.assertEqual([record["code"] for record in records], expected)
            for record in records:
                code = record["code"]
                filename = (
                    f"{code}.json"
                    if code_counts[code] == 1
                    else f"{code}-{record['templateSha256'][:12]}.json"
                )
                saved = json.loads((out / filename).read_text("utf8"))
                self.assertEqual(saved, record)

    def test_explicit_selection_writes_only_selected_codes(self):
        selected = ["EY", "HN", "KA", "JE"]
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "out"
            calls = []
            self.run_main(["--out", str(out), "--codes", *selected], calls)

            self.assertEqual(calls, selected)
            names = sorted(path.name for path in out.iterdir())
            self.assertEqual(names, sorted([*(f"{code}.json" for code in selected),
                                            "delivery-selection.json"]))
            self.assertNotIn("delivery-batch.json", names)

            records = json.loads((out / "delivery-selection.json").read_text("utf8"))
            self.assertEqual([record["code"] for record in records], sorted(selected))
            for code in selected:
                saved = json.loads((out / f"{code}.json").read_text("utf8"))
                self.assertEqual(saved["code"], code)

    def test_code_filenames_are_used_verbatim(self):
        selected = ["JD6-4", "JD6", "JD"]
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "out"
            calls = []
            self.run_main(["--out", str(out), "--codes", *selected], calls)

            self.assertCountEqual(calls, selected)
            names = sorted(path.name for path in out.iterdir())
            self.assertEqual(names, sorted([*(f"{code}.json" for code in selected),
                                            "delivery-selection.json"]))
            self.assertTrue((out / "JD6-4.json").is_file())

    def test_invalid_selection_stops_before_output_or_excel(self):
        for args in ([], ["ZZ"], ["J"], ["ey"], [""], ["EY", "--codes", "HN"],
                     ["EY", "EY"], ["EY", "HN", "EY"]):
            with self.subTest(args=args), TemporaryDirectory() as tmp:
                out = Path(tmp) / "out"
                with patch.object(batch, "run") as run, redirect_stderr(io.StringIO()):
                    with self.assertRaises(SystemExit) as exc:
                        batch.main(["--out", str(out), "--codes", *args])
                    self.assertEqual(exc.exception.code, 2)
                    run.assert_not_called()
                self.assertFalse(out.exists())

    def test_unselected_templates_are_not_executed(self):
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "out"
            calls = []
            self.run_main(["--out", str(out), "--codes", "KA"], calls)

            self.assertEqual(calls, ["KA"])
            self.assertEqual(sorted(path.name for path in out.iterdir()),
                             ["KA.json", "delivery-selection.json"])
            for code in sorted(
                {*batch.FIELDS, *batch.BALANCES, *batch.R3_SUBJECTS} - {"KA"}
            ):
                self.assertFalse((out / f"{code}.json").exists())

    def test_multi_template_code_selects_every_version_with_distinct_files(self):
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "out"
            calls = []

            def fake_run(key, layout, folder, coverage, *, diagnostics):
                calls.append((layout["code"], key))
                return valid_record(key, layout)

            with patch.object(batch, "run", side_effect=fake_run), patch.object(
                batch, "read_coverage", return_value={}
            ), redirect_stdout(io.StringIO()):
                batch.main(["--out", str(out), "--codes", "EF", "EG"])

            self.assertEqual(sorted(code for code, _ in calls), ["EF", "EF", "EG", "EG"])
            self.assertEqual(len({key for _, key in calls}), 4)
            names = sorted(path.name for path in out.iterdir())
            self.assertEqual(
                names,
                sorted(
                    [
                        *(f"{code}-{key[:12]}.json" for code, key in calls),
                        "delivery-selection.json",
                    ]
                ),
            )
            records = json.loads(
                (out / "delivery-selection.json").read_text("utf8")
            )
            self.assertEqual(
                [(record["code"], record["templateSha256"]) for record in records],
                sorted(calls, key=lambda item: (item[0], item[1])),
            )

    def test_ef_eg_fixtures_cover_balance_and_check_table_inputs(self):
        expected = {
            "EF": ("应收利息明细表", "应收利息检查表"),
            "EG": ("应收股利审定表", "应收股利检查表"),
        }
        for code, (balance_sheet, check_sheet) in expected.items():
            with self.subTest(code=code):
                book, entries, targets, totals = batch.fixture(code)
                book.close()
                self.assertIsInstance(entries, list)
                self.assertEqual(len(entries), 3)
                self.assertEqual(entries[0]["sheet"], balance_sheet)
                self.assertEqual({entry["sheet"] for entry in entries[1:]}, {check_sheet})
                self.assertEqual(len(targets), 7)
                self.assertEqual(len(totals), 1)
                self.assertEqual(len(batch.R3_SUBJECTS[code]["readback"]), 2)


if __name__ == "__main__":
    unittest.main()
