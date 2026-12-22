"""Acceptance and rejection cases for complete-delivery evidence."""

import unittest

from scripts.delivery_evidence import validate_delivery


KEY = "a" * 64
LAYOUT = {"name": "测试模板", "code": "FG"}


def success_record():
    return {
        "templateSha256": KEY,
        "code": "FG",
        "attempted": True,
        "passed": True,
        "exitCode": 0,
        "plannedCells": 12,
        "writtenCells": 12,
        "verifiedCells": 12,
        "expectedTotals": 4,
        "verifiedTotals": 4,
        "formulaCount": 6,
        "expectedFormulas": 6,
        "unchangedPlaceholders": 2,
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


def blocked_record():
    record = success_record()
    record.update(
        passed=False,
        exitCode=1,
        verifiedCells=0,
        verifiedTotals=0,
        formulaCount=0,
        outputExists=False,
        oraclePassed=False,
        checks={
            "formulaPreservation": False,
            "sumRanges": True,
            "excelErrors": False,
            "effective": False,
        },
        failures=["formulaPreservation", "excelErrors"],
    )
    return record


_UNSET = object()


class DeliveryEvidenceTests(unittest.TestCase):
    def assert_rejected(self, record, key=_UNSET, layout=_UNSET):
        actual_key = KEY if key is _UNSET else key
        actual_layout = LAYOUT if layout is _UNSET else layout
        with self.assertRaises(ValueError):
            validate_delivery(actual_key, actual_layout, record)

    def test_accepts_valid_success_and_blocked_records(self):
        self.assertIsNone(validate_delivery(KEY, LAYOUT, success_record()))
        self.assertIsNone(validate_delivery(KEY, LAYOUT, blocked_record()))

        record = success_record()
        record["unchangedPlaceholders"] = 0
        self.assertIsNone(validate_delivery(KEY, LAYOUT, record))

    def test_rejects_invalid_key_layout_and_template_identity(self):
        self.assert_rejected(success_record(), key="a" * 63)
        self.assert_rejected(success_record(), key="g" * 64)
        self.assert_rejected(success_record(), layout={"name": "缺少代码"})
        self.assert_rejected(success_record(), layout={"code": ""})

        record = success_record()
        record["templateSha256"] = "b" * 64
        self.assert_rejected(record)

        record = success_record()
        record["code"] = "ZZ"
        self.assert_rejected(record)

    def test_rejects_missing_record_fields(self):
        for field in (
            "templateSha256", "code", "attempted", "passed", "exitCode",
            "plannedCells", "writtenCells", "verifiedCells", "expectedTotals",
            "verifiedTotals", "formulaCount", "expectedFormulas",
            "unchangedPlaceholders", "acceptedErrors", "outputExists",
            "oraclePassed", "checks", "failures",
        ):
            with self.subTest(field=field):
                record = success_record()
                del record[field]
                self.assert_rejected(record)

        for field in (
            "formulaPreservation", "sumRanges", "excelErrors", "effective",
        ):
            with self.subTest(check=field):
                record = success_record()
                del record["checks"][field]
                self.assert_rejected(record)

    def test_rejects_bad_field_types_and_negative_counts(self):
        for field, bad in (
            ("attempted", 1), ("passed", 1), ("outputExists", "true"),
            ("oraclePassed", 0), ("exitCode", True), ("exitCode", False),
            ("exitCode", 2), ("exitCode", 0.0),
            ("checks", []), ("failures", "formulaPreservation"),
            ("failures", ["formulaPreservation", 1]), ("failures", [""]),
        ):
            with self.subTest(field=field, bad=bad):
                record = success_record()
                record[field] = bad
                self.assert_rejected(record)

        for field in (
            "plannedCells", "writtenCells", "verifiedCells", "expectedTotals",
            "verifiedTotals", "formulaCount", "expectedFormulas",
            "unchangedPlaceholders", "acceptedErrors",
        ):
            for bad in (True, False, -1, 1.5, "1", None):
                with self.subTest(field=field, bad=bad):
                    record = success_record()
                    record[field] = bad
                    self.assert_rejected(record)

        record = success_record()
        record["checks"]["effective"] = 1
        self.assert_rejected(record)

    def test_rejects_untried_or_contradictory_outcomes(self):
        record = success_record()
        record["attempted"] = False
        self.assert_rejected(record)

        record = success_record()
        record["passed"] = False
        self.assert_rejected(record)

        record = success_record()
        record["exitCode"] = 1
        self.assert_rejected(record)

        record = blocked_record()
        record["passed"] = True
        self.assert_rejected(record)

        record = blocked_record()
        record["exitCode"] = 0
        self.assert_rejected(record)

    def test_passed_record_requires_complete_consistent_evidence(self):
        for field, bad in (
            ("plannedCells", 11), ("writtenCells", 11), ("verifiedCells", 11),
            ("expectedTotals", 3), ("verifiedTotals", 3),
            ("formulaCount", 5), ("expectedFormulas", 5),
            ("acceptedErrors", 1), ("outputExists", False),
            ("oraclePassed", False), ("failures", ["effective"]),
        ):
            with self.subTest(field=field, bad=bad):
                record = success_record()
                record[field] = bad
                self.assert_rejected(record)

        for field in ("formulaPreservation", "sumRanges", "excelErrors", "effective"):
            with self.subTest(check=field):
                record = success_record()
                record["checks"][field] = False
                self.assert_rejected(record)

        for field in ("plannedCells", "writtenCells", "verifiedCells"):
            with self.subTest(zero=field):
                record = success_record()
                record[field] = 0
                self.assert_rejected(record)

        record = success_record()
        record["formulaCount"] = 0
        record["expectedFormulas"] = 0
        self.assert_rejected(record)

    def test_blocked_record_requires_withheld_failed_evidence(self):
        for field, bad in (
            ("writtenCells", 11), ("outputExists", True),
            ("oraclePassed", True), ("failures", []),
        ):
            with self.subTest(field=field, bad=bad):
                record = blocked_record()
                record[field] = bad
                self.assert_rejected(record)

        record = blocked_record()
        record["checks"]["effective"] = True
        self.assert_rejected(record)

        record = blocked_record()
        record["plannedCells"] = 0
        record["writtenCells"] = 0
        self.assert_rejected(record)


if __name__ == "__main__":
    unittest.main()
