from __future__ import annotations

import copy
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

from benchmarks import runner
from benchmarks.evaluator import calibrate, compare


REQUIRED_IDS = {"ET", "HC", "JA", "EI3", "P1", "P4", "P5", "N1", "N2", "N4", "E1"}


class BenchTests(unittest.TestCase):
    def test_catalog_has_required_cases_and_layers(self) -> None:
        cases = [runner.load_case(name) for name in runner.IDS]
        self.assertGreaterEqual(len(cases), 8)
        self.assertLessEqual(len(cases), 12)
        self.assertEqual({case["id"] for case in cases}, REQUIRED_IDS)
        self.assertEqual(
            {case["id"] for case in cases if "template" in case},
            {"ET", "HC", "JA", "EI3"},
        )
        self.assertTrue(all("selftest" in case["layers"] for case in cases))
        self.assertTrue(all("plan" in case["layers"] for case in cases if case["id"] in {"N1", "N2", "N4"}))

    def test_evaluator_calibration_is_strict(self) -> None:
        self.assertEqual(compare({"v": Decimal("100.00")}, {"v": Decimal("100.00")}), [])
        self.assertTrue(compare({"v": Decimal("0")}, {"v": None}), "blank must not equal zero")
        self.assertTrue(compare({"v": Decimal("100.00")}, {"v": Decimal("99.99")}))
        self.assertEqual(compare({"v": Decimal("100.00")}, {"v": Decimal("99.99")}, tolerance=Decimal("0.01")), [])
        self.assertTrue(compare({"v": "文本"}, {"v": 100}))
        self.assertTrue(compare({"v": Decimal("1")}, {"v": Decimal("1"), "extra": Decimal("2")}))

    def test_selftest_layer_covers_all_cases(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            for name in runner.IDS:
                result = runner.run_case(runner.load_case(name), "selftest", Path(folder))
                self.assertEqual(result["status"], "pass", f"{name}: {result.get('reason')}")
                self.assertTrue(all(result["calibration"].values()), name)

    def test_wrong_expected_value_fails_calibration(self) -> None:
        case = copy.deepcopy(runner.load_case("P1"))
        case["expected"]["values"]["opening"] = Decimal("25000.01")
        with tempfile.TemporaryDirectory() as folder:
            result = runner.run_case(case, "selftest", Path(folder))
        self.assertEqual(result["status"], "fail")
        self.assertIn("evaluator calibration", result.get("reason", ""))
        calibration = calibrate({"v": Decimal("2.00")}, {"v": Decimal("1.00")})
        self.assertTrue(calibration["red"])


if __name__ == "__main__":
    unittest.main()
