"""Effective audit results and redaction rules for expense and subject workbooks."""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from decimal import Decimal
from pathlib import Path
from typing import Any

from openpyxl.utils import column_index_from_string

from .excel_common import _fail, _missing_audit_checks, _parse_cell, _read_cells


def _normalize_location(value: Any) -> str | None:
    if not isinstance(value, str):
        return None
    text = value.strip()
    if "!" not in text:
        return None
    sheet, cell = text.rsplit("!", 1)
    cell = cell.replace("$", "").strip().upper()
    if not sheet or not cell:
        return None
    return f"{sheet}!{cell}"


def _accepted_existing_errors(profile: dict[str, Any]) -> list[dict[str, str]]:
    cfg = profile.get("verify") or {}
    raw = cfg.get(
        "acceptedExistingErrors",
        cfg.get("accepted_existing_errors", []),
    )
    if raw is None or raw == "":
        return []
    if not isinstance(raw, list):
        _fail(
            "excel_expense_profile_invalid",
            "profile.verify.acceptedExistingErrors 必须是 "
            "{\"location\":\"sheet!cell\",\"errorValue\":\"#NAME?\"} 对象数组。",
        )
    places: dict[str, str] = {}
    for item in raw:
        if not isinstance(item, dict):
            _fail(
                "excel_expense_profile_invalid",
                "profile.verify.acceptedExistingErrors 的每一项必须是 "
                "{\"location\":\"sheet!cell\",\"errorValue\":\"#NAME?\"} 对象。",
            )
        normalized = _normalize_location(item.get("location"))
        error_value = item.get("errorValue")
        if normalized is None:
            _fail(
                "excel_expense_profile_invalid",
                "profile.verify.acceptedExistingErrors[].location 必须是 sheet!cell。",
            )
        if not isinstance(error_value, str) or not error_value.strip():
            _fail(
                "excel_expense_profile_invalid",
                "profile.verify.acceptedExistingErrors[].errorValue 必须是非空字符串。",
            )
        if normalized in places:
            _fail(
                "excel_expense_profile_invalid",
                f"profile.verify.acceptedExistingErrors 中位置 {normalized!r} 重复；每个位置只列一次。",
            )
        places[normalized] = error_value.strip()
    return [
        {"location": location, "errorValue": error_value}
        for location, error_value in places.items()
    ]


def _verifier_exit_matches(exit_code: int, raw_passed: bool) -> bool:
    """Whether audit_verify's process code matches its JSON raw conclusion."""

    return (exit_code == 0 and raw_passed) or (
        exit_code == 1 and not raw_passed
    )


def _check_saved_totals(path: Path, totals: list[dict]) -> int:
    """Compare Excel's recalculated formula caches with journal amounts in cents."""
    from openpyxl import load_workbook

    expected = {
        (t["sheet"], *_parse_cell(t["addr"], "total")): t for t in totals
    }
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        actual = _read_cells(book, expected)
        for key, t in expected.items():
            value = getattr(actual.get(key), "value", None)
            if type(value) not in (float, int) or Decimal(str(value)) * 100 != t["cents"]:
                _fail("excel_expense_total_mismatch",
                      f"{t['sheet']}!{t['addr']} 重算值与来源核对数不符或缺少结果。", exit_code=1)
    finally:
        book.close()
    return len(expected)


def _cached_values(path: Path, locations: set[str], data_type: str) -> dict[str, str]:
    """Read actual saved values, independent of Excel display width and console encoding."""
    from openpyxl import load_workbook

    if not locations:
        return {}
    result = {}
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        targets = {}
        for location in locations:
            sheet, address = location.rsplit("!", 1)
            match = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]*)", address)
            if sheet in book.sheetnames and match is not None:
                column = column_index_from_string(match.group(1))
                targets[(sheet, int(match.group(2)), column)] = location
        actual = _read_cells(book, targets) if targets else {}
        for target, location in targets.items():
            cell = actual.get(target)
            if cell is None:
                continue
            cell_type = cell.data_type
            type_matches = cell_type == data_type or (
                data_type == "s" and cell_type == "str"
            )
            if type_matches and isinstance(cell.value, str) and cell.value:
                result[location] = cell.value
    finally:
        book.close()
    return result


def _unchanged_placeholders(
    raw: dict[str, Any], template: Path, delivered: Path,
) -> set[str]:
    # The verifier truncates the text in its report. Compare full cell values.
    locations = {
        item["location"] for item in raw.get("failures", [])
        if isinstance(item, dict) and item.get("type") == "placeholder_residual"
        and isinstance(item.get("location"), str) and "!" in item["location"]
    }
    before = _cached_values(template, locations, "s")
    after = _cached_values(delivered, locations, "s")
    return {loc for loc, value in before.items() if after.get(loc) == value}


def _evaluate_verification(
    raw: dict[str, Any], accepted_existing: Sequence[Mapping[str, Any]],
    baseline_errors: Mapping[str, str], unchanged_placeholders: set[str] | None = None,
) -> dict[str, Any]:
    """Only excuse independently confirmed template issues under the profile policy."""

    accepted_map: dict[str, str] = {}
    for entry in accepted_existing or []:
        if not isinstance(entry, Mapping):
            continue
        location = _normalize_location(entry.get("location"))
        error_value = entry.get("errorValue")
        if location and isinstance(error_value, str) and error_value.strip():
            accepted_map[location] = error_value.strip()

    raw_failures = raw.get("failures")
    malformed_failure_count = 0
    failures: list[dict[str, Any]] = []
    if isinstance(raw_failures, list):
        for item in raw_failures:
            if isinstance(item, dict):
                failures.append(item)
            else:
                malformed_failure_count += 1
    elif raw_failures is not None:
        malformed_failure_count += 1
    accepted_hits: list[dict[str, Any]] = []
    remaining: list[dict[str, Any]] = []
    used: set[str] = set()
    retained: set[str] = set()
    for item in failures:
        location = _normalize_location(
            item.get("location")
            or f"{item.get('sheet', '')}!{item.get('cell', '')}"
        )
        expected_value = accepted_map.get(location) if location else None
        actual_value = item.get("errorValue")
        if isinstance(actual_value, str):
            actual_value = actual_value.strip()
        else:
            actual_value = None
        if (
            item.get("type") == "excel_error"
            and location is not None
            and expected_value is not None
            and actual_value == expected_value
            and baseline_errors.get(location) == expected_value
        ):
            accepted_hits.append(
                {
                    "location": location,
                    "errorValue": item.get("errorValue"),
                    "message": "已由 profile.verify.acceptedExistingErrors 明确接受的模板既有错误",
                }
            )
            used.add(location)
        elif (
            item.get("type") == "placeholder_residual"
            and unchanged_placeholders and location in unchanged_placeholders
        ):
            retained.add(location)
        else:
            remaining.append(item)

    raw_checks = raw.get("checks")
    other_check_failed: list[str] = []
    if raw_checks is None:
        raw_checks = {}
    if isinstance(raw_checks, dict):
        other_check_failed = [
            name
            for name, check in raw_checks.items()
            if name not in ("excelErrors", "placeholders")
            and isinstance(check, dict)
            and check.get("passed") is False
        ]
        for name, count_key, matched in (
            ("excelErrors", "errorCount", len(used)),
            ("placeholders", "hitCount", len(retained)),
        ):
            check = raw_checks.get(name, {})
            if not isinstance(check, dict):
                other_check_failed.append(name)
            elif matched or check.get("passed") is False:
                if not (
                    matched and check.get("checked") is True
                    and check.get("passed") is False and check.get(count_key) == matched
                ):
                    other_check_failed.append(name)
    else:
        other_check_failed.append("malformedChecks")

    raw_warnings = raw.get("warnings")
    warning_items: list[Any] = []
    malformed_warnings = False
    if raw_warnings is None:
        warning_items = []
    elif isinstance(raw_warnings, list):
        warning_items = raw_warnings
    else:
        malformed_warnings = True
    formula_modified = [
        item
        for item in warning_items
        if isinstance(item, dict) and item.get("type") == "formula_modified"
    ]
    hard_ok = (
        not other_check_failed
        and not formula_modified
        and not malformed_warnings
    )
    raw_passed = raw.get("passed") is True
    effective_passed = (
        hard_ok
        and malformed_failure_count == 0
        and (
            (raw_passed and not remaining)
            or (raw.get("passed") is False and bool(accepted_hits or retained) and not remaining)
        )
    )
    return {
        "passed": bool(effective_passed),
        "rawPassed": raw_passed,
        "acceptedExistingErrors": accepted_hits,
        "unchangedPlaceholderCount": len(retained),
        "unusedAcceptedExistingErrors": sorted(set(accepted_map) - used),
        "remainingFailureCount": len(remaining),
        "malformedFailureCount": malformed_failure_count,
        "hardCheckFailures": other_check_failed,
        "formulaModifiedWarningCount": len(formula_modified),
    }


def _sum_range_details(item: dict) -> dict:
    """Keep only the verifier's single-column range and suspected row numbers."""
    span, rows = item.get("sumRange"), item.get("missedRows")
    if item.get("type") != "sum_range_truncated" or not isinstance(span, str):
        return {}
    match = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]{0,6}):\1([1-9][0-9]{0,6})", span)
    if not match or column_index_from_string(match[1]) > 16384:
        return {}
    if not (int(match[2]) <= int(match[3]) <= 1048576):
        return {}
    if not isinstance(rows, list) or not rows or not all(
        type(row) is int and 1 <= row <= 1048576 for row in rows
    ):
        return {}
    return {"sumRange": span, "missedRows": rows.copy()}


def _sanitize_verification(raw: dict[str, Any]) -> dict[str, Any]:
    """Return a verifier report without cell contents, amounts or messages.

    The external verifier is designed for local diagnostics and embeds values
    in some failure records (for example placeholder text, stale-year content
    or tieout differences).  The expense CLI therefore keeps only machine
    stable keys and sheet!cell addresses in its JSON output.  The raw report is
    still used internally for the explicit-existing-error policy; run
    ``audit_verify.py`` directly on the output if full context is needed.
    """

    keep_item_keys = ("type", "location", "sheet", "cell", "errorValue", "pattern")

    def _sanitize_items(items: Any) -> list[dict[str, Any]]:
        output: list[dict[str, Any]] = []
        for item in items or []:
            if not isinstance(item, dict):
                continue
            safe = {key: item[key] for key in keep_item_keys if key in item}
            safe.update(_sum_range_details(item))
            output.append(safe)
        return output

    safe_checks: dict[str, Any] = {}
    for name, check in (raw.get("checks") or {}).items():
        if isinstance(check, dict):
            safe_checks[name] = {
                key: value
                for key, value in check.items()
                if key not in {"detail", "message"}
            }
        else:
            safe_checks[name] = check
    return {
        "passed": raw.get("passed") is True,
        "delivered": raw.get("delivered"),
        "template": raw.get("template"),
        "checks": safe_checks,
        "failures": _sanitize_items(raw.get("failures")),
        "warnings": _sanitize_items(raw.get("warnings")),
        "redacted": True,
        "redactionNote": "expense CLI 不输出单元格内容/金额/长消息；完整诊断请直接运行 audit_verify.py。",
    }


def _record_verification(
    result: dict, verification: dict, exit_code: int, effective_verify: dict,
    accepted_existing_errors: list, baseline_errors: dict, compare_placeholders: bool,
    template_path: Path, temp_out: Path, subject_code: str,
) -> bool:
    """Record only sanitized details, then require the effective verdict and exit code to agree."""
    failures = result["failures"]
    warnings = result["warnings"]

    def add_failure(failure_type: str, message: str) -> None:
        failures.append({"type": failure_type, "message": message})

    effective = _evaluate_verification(
        verification, accepted_existing_errors, baseline_errors,
        _unchanged_placeholders(verification, template_path, temp_out)
        if compare_placeholders else None,
    )
    missing = _missing_audit_checks(verification, effective_verify)
    if missing:
        effective["passed"] = False
        add_failure("excel_verification_incomplete", "未取得完整审核结果：" + ", ".join(missing))
    raw_passed = verification.get("passed") is True
    exit_matches = _verifier_exit_matches(
        exit_code, raw_passed
    )
    effective["verifierExitCode"] = exit_code
    effective["exitCodeConsistent"] = exit_matches
    if effective["passed"] and not exit_matches:
        effective["passed"] = False
        add_failure(
            "excel_expense_verify_exit_mismatch",
            f"填后审核进程退出码 {exit_code} 与其 JSON 结论"
            f"（passed={raw_passed}）不一致；本次审核不通过。",
        )
    result["verification"] = _sanitize_verification(verification)
    if subject_code == "6601" and any(
        failure.get("location") == "销售费用截止测试!A16"
        and failure.get("errorValue") == "#NAME?"
        for failure in result["verification"]["failures"]
    ):
        warnings.append({
            "type": "excel_expense_hd_cutoff_function",
            "message": "销售费用截止测试!A16 出现 #NAME?，请检查 Excel 加载项中的 cw_clp 函数并核对截止日期。",
        })
    result["verificationEffective"] = effective
    if effective["unusedAcceptedExistingErrors"]:
        warnings.append(
            {
                "type": "excel_expense_accepted_error_unused",
                "message": "profile.verify.acceptedExistingErrors 中有些签认未同时匹配模板重算结果与填后错误："
                + ", ".join(effective["unusedAcceptedExistingErrors"]),
            }
        )
    if not effective["passed"]:
        if effective["hardCheckFailures"]:
            add_failure(
                "excel_expense_hard_check_failed",
                "审核硬门禁未通过："
                + ", ".join(effective["hardCheckFailures"]),
            )
        if effective["formulaModifiedWarningCount"]:
            add_failure(
                "excel_expense_formula_modified",
                "审核检测到公式文本改写（formula_modified 告警）；本工具按硬门禁视为失败。",
            )
        if effective["malformedFailureCount"]:
            add_failure(
                "excel_expense_malformed_verifier_failure",
                "审核报告包含无法解析的 failures 条目；本工具按失败处理。",
            )
        if effective["remainingFailureCount"] > 0 or not failures:
            add_failure(
                "excel_verification_failed",
                f"填后审核未通过（剩余失败 {effective['remainingFailureCount']} 项）；详情见 verification。",
            )
        return False
    return True
