"""Strict validation for complete-delivery evidence records.

The caller owns the actual Excel run, evidence generation and final acceptance;
this module only checks that a sanitized evidence record describes one
unambiguous delivery outcome.
"""

import re


_SHA256 = re.compile(r"[0-9a-fA-F]{64}\Z")

_RECORD_FIELDS = (
    "templateSha256",
    "code",
    "attempted",
    "passed",
    "exitCode",
    "plannedCells",
    "writtenCells",
    "verifiedCells",
    "expectedTotals",
    "verifiedTotals",
    "formulaCount",
    "expectedFormulas",
    "unchangedPlaceholders",
    "acceptedErrors",
    "outputExists",
    "oraclePassed",
    "checks",
    "failures",
)

_BOOL_FIELDS = ("attempted", "passed", "outputExists", "oraclePassed")

_COUNT_FIELDS = (
    "plannedCells",
    "writtenCells",
    "verifiedCells",
    "expectedTotals",
    "verifiedTotals",
    "formulaCount",
    "expectedFormulas",
    "unchangedPlaceholders",
    "acceptedErrors",
)

_CHECK_FIELDS = (
    "formulaPreservation",
    "sumRanges",
    "excelErrors",
    "effective",
)


def validate_delivery(key, layout, record):
    """Return ``None`` for a valid record, otherwise raise ``ValueError``."""
    if not isinstance(key, str) or _SHA256.fullmatch(key) is None:
        raise ValueError("key must be a complete SHA-256 hex digest")
    if not isinstance(layout, dict):
        raise ValueError("layout must be a dict")
    if not isinstance(record, dict):
        raise ValueError("record must be a dict")

    missing = [field for field in _RECORD_FIELDS if field not in record]
    if missing:
        raise ValueError(f"record is missing required fields: {', '.join(missing)}")

    code = layout.get("code")
    if not isinstance(code, str) or not code:
        raise ValueError("layout must contain a non-empty string code")
    if record["templateSha256"] != key:
        raise ValueError("templateSha256 does not match key")
    if record["code"] != code:
        raise ValueError("record code does not match layout code")

    for field in _BOOL_FIELDS:
        if type(record[field]) is not bool:
            raise ValueError(f"{field} must be a bool")
    if record["attempted"] is not True:
        raise ValueError("attempted must be True")

    exit_code = record["exitCode"]
    if type(exit_code) is not int or exit_code not in (0, 1):
        raise ValueError("exitCode must be 0 or 1")

    for field in _COUNT_FIELDS:
        value = record[field]
        if type(value) is not int or value < 0:
            raise ValueError(f"{field} must be a non-negative int")

    checks = record["checks"]
    if not isinstance(checks, dict):
        raise ValueError("checks must be a dict")
    for field in _CHECK_FIELDS:
        if field not in checks:
            raise ValueError(f"checks is missing required field: {field}")
        if type(checks[field]) is not bool:
            raise ValueError(f"checks.{field} must be a bool")

    failures = record["failures"]
    if not isinstance(failures, list):
        raise ValueError("failures must be a list of error-category strings")
    for failure in failures:
        if not isinstance(failure, str) or not failure.strip():
            raise ValueError("failures must contain only non-empty strings")

    planned = record["plannedCells"]
    written = record["writtenCells"]
    verified = record["verifiedCells"]
    expected_totals = record["expectedTotals"]
    verified_totals = record["verifiedTotals"]
    formula_count = record["formulaCount"]
    expected_formulas = record["expectedFormulas"]

    if record["passed"]:
        if exit_code != 0:
            raise ValueError("a passed record must have exitCode 0")
        if not (planned == written == verified and planned > 0):
            raise ValueError("passed cell counts must be equal and greater than zero")
        if expected_totals != verified_totals:
            raise ValueError("expectedTotals and verifiedTotals must match")
        if formula_count != expected_formulas or formula_count <= 0:
            raise ValueError("formula counts must match and be greater than zero")
        if record["acceptedErrors"] != 0:
            raise ValueError("acceptedErrors must be zero for a passed record")
        if record["outputExists"] is not True:
            raise ValueError("a passed record must have an output")
        if record["oraclePassed"] is not True:
            raise ValueError("oraclePassed must be True for a passed record")
        if not all(checks[field] for field in _CHECK_FIELDS):
            raise ValueError("all checks must be True for a passed record")
        if failures:
            raise ValueError("failures must be empty for a passed record")
        return None

    if exit_code != 1:
        raise ValueError("a blocked record must have exitCode 1")
    if not (planned == written and planned > 0):
        raise ValueError("blocked plannedCells and writtenCells must be equal and greater than zero")
    if record["outputExists"] is not False:
        raise ValueError("a blocked record must not have an output")
    if record["oraclePassed"] is not False:
        raise ValueError("oraclePassed must be False for a blocked record")
    if checks["effective"] is not False:
        raise ValueError("checks.effective must be False for a blocked record")
    if not failures:
        raise ValueError("a blocked record must contain a failure category")
    return None
