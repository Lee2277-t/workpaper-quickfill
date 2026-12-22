"""R11 方案 2：只读、基于精确证据的原模板既有错格签认建议。

本模块只做两件事：
1. 调用 ``subjects.describe`` 取得空白原模板的只读预检证据；
2. 严格按“已证实根因”二分，输出可供 ``verify.acceptedExistingErrors``
   使用的签认建议，以及必须人工复核的拦截清单。

它不写任何文件、不启动 Excel / COM，也不放宽任何审核门禁：
仅当空白副本错误值确为 ``#NAME?``，且位置命中弯引号 IF 只读预检或
外接函数 ``_xll.*`` 根因分类时，才可能进入推荐签认；其余错误
（#REF! / #DIV/0! / #VALUE! / #NUM! / #N/A / #SPILL! / #CALC!、
未知根因 #NAME?、潜在 #REF! 断链、完整交付拦截）一律人工复核。
"""

from __future__ import annotations

import copy
import json
import re
import time
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

from . import subjects
from .errors import _FillError

COMMAND = "preflight-signoff"
SUPPORTED_SUFFIXES = (".xlsx", ".xlsm")
SIGNOFF_ERROR_VALUE = "#NAME?"
UNKNOWN_STATUS = "unknown"

SAFETY_NOTE = (
    "此建议仅来自空白原模板只读证据；正式 fill 仍会通过桌面 Excel 独立重算空白基线副本，"
    "位置与错值必须逐格一致，且填后新增的任何公式错误都会被 100% 拦截"
)

_CELL_RE = re.compile(r"^([A-Za-z]{1,3})([1-9][0-9]*)$")
_MAX_COLUMN = 16384
_MAX_ROW = 1048576
_FULL_DELIVERY_LOCATION = "fullDelivery"

_MANUAL_REASON_TEXT = {
    "broken_ref_actual": (
        "公式含实际 #REF! 断链（空白副本已呈现 Excel 错误），属必须修复的公式错误，"
        "不得签认豁免，须人工复核。"
    ),
    "broken_ref_latent": (
        "原模板公式含潜在 #REF! 断链（空白副本暂未显示为该错误），"
        "不得签认豁免，须人工复核。"
    ),
    "unknown_name_error": (
        "空白副本出现 #NAME?，但未命中弯引号或外接函数的已证实只读根因，"
        "根因未知，不得签认豁免，须人工复核。"
    ),
    "formula_runtime_error": (
        "空白副本出现 #REF! / #DIV/0! / #VALUE! / #NUM! / #N/A / #SPILL! / #CALC! "
        "等公式运行期错误（或错误证据冲突/无效），不得签认豁免，须人工复核。"
    ),
    "full_delivery_blocked": (
        "该模板完整交付验收已被拦截（如 HN 求和范围截断、JE Excel 错误拦截），"
        "不能仅凭既有错格签认放行，须人工复核。"
    ),
}

_SIGNOFF_REASON_TEXT = {
    "curly_quote": "空白副本 #NAME? 命中只读预检证实的弯引号 IF 公式根因",
    "external_function_direct": "命中外接函数（_xll.*）直接调用的只读根因",
    "external_function_upstream": "命中外接函数错误沿公式依赖上溯的只读根因",
}

_RESOLVED_BY_QUOTE_REPAIR_TEXT = (
    "该受控修复副本已由弯引号外科修复剔除本格公式中的未加引号中文弯引号；"
    "现场只读预检不再命中弯引号，且本格既无实际 #REF! 断链，也无 _xll.* 直接调用或"
    "依赖上溯根因，原 #NAME? 已由弯引号修复消除，无需签认或人工复核。"
)


def _column_number(letters: str) -> int:
    value = 0
    for letter in letters.upper():
        value = value * 26 + ord(letter) - 64
    return value


def _normalize_location(value: Any) -> str | None:
    """Return ``Sheet!CELL`` with an uppercase, dollar-free cell coordinate."""

    if not isinstance(value, str):
        return None
    text = value.strip()
    if "!" not in text:
        return None
    sheet, _, coordinate = text.rpartition("!")
    if not sheet.strip():
        return None
    coordinate = coordinate.replace("$", "").strip().upper()
    match = _CELL_RE.fullmatch(coordinate)
    if match is None:
        return None
    letters, row_text = match.groups()
    row = int(row_text)
    column = _column_number(letters)
    if column > _MAX_COLUMN or row > _MAX_ROW:
        return None
    return f"{sheet}!{letters.upper()}{row}"


def _location_sort_key(location: Any) -> tuple:
    """Deterministic sheet -> row -> column order; non-cell records come last."""

    text = location if isinstance(location, str) else str(location)
    if "!" in text:
        sheet, _, cell = text.rpartition("!")
        match = _CELL_RE.fullmatch(cell)
        if match is not None:
            letters, row_text = match.groups()
            column = _column_number(letters)
            if column <= _MAX_COLUMN and int(row_text) <= _MAX_ROW:
                return (0, sheet.casefold(), sheet, int(row_text), column, text)
    return (1, "", text, 0, 0, text)


def _raw_entry_location(entry: Any) -> Any:
    if isinstance(entry, str):
        return entry
    if isinstance(entry, Mapping):
        location = entry.get("location")
        if isinstance(location, str) and location.strip():
            return location
        sheet, cell = entry.get("sheet"), entry.get("cell")
        if isinstance(sheet, str) and isinstance(cell, str) and sheet and cell:
            return f"{sheet}!{cell}"
    return None


def _entry_location(entry: Any) -> str | None:
    return _normalize_location(_raw_entry_location(entry))


def _as_entries(value: Any) -> list:
    if value is None:
        return []
    if isinstance(value, str):
        return [value]
    if isinstance(value, Mapping):
        return [value]
    if isinstance(value, (list, tuple)):
        return [item for item in value if isinstance(item, (Mapping, str))]
    return []


def _normalize_location_list(value: Any) -> list[str]:
    locations: list[str] = []
    for entry in _as_entries(value):
        location = _normalize_location(_raw_entry_location(entry))
        if location is not None and location not in locations:
            locations.append(location)
    return locations


def _entry_error(entry: Any) -> Any:
    if not isinstance(entry, Mapping):
        return None
    for key in ("error", "errorValue", "blankRecalcError"):
        if key in entry:
            value = entry.get(key)
            return value.strip() if isinstance(value, str) else value
    return None


def _root_error_is_name(entry: Any) -> bool:
    """A root-cause entry with an explicit non-#NAME? error is not proof."""

    value = _entry_error(entry)
    if value is None:
        return True
    return isinstance(value, str) and value == SIGNOFF_ERROR_VALUE


def _collect_root_causes(described: Mapping[str, Any]):
    formula = described.get("formulaPreflight")
    if not isinstance(formula, Mapping):
        formula = {}
    curly_raw = formula.get("ifCurlyQuoteLocations")
    if curly_raw is None:
        curly_raw = formula.get("curlyQuoteLocations")
    curly = set(_normalize_location_list(curly_raw))

    breakdown = formula.get("brokenReferenceBreakdown")
    if not isinstance(breakdown, Mapping):
        breakdown = {}
    latent = set(_normalize_location_list(breakdown.get("latentLocations")))
    actual = set(_normalize_location_list(breakdown.get("actualErrorLocations")))

    external = described.get("externalFunctionPreflight")
    if not isinstance(external, Mapping):
        external = described.get("externalFunctions")
    classification: Mapping[str, Any] = {}
    if isinstance(external, Mapping):
        candidate = external.get("errorClassification")
        if isinstance(candidate, Mapping):
            classification = candidate
        elif any(key in external for key in ("directCall", "possibleUpstream", "unknownCause")):
            classification = external

    direct: dict[str, list[str]] = {}
    for entry in _as_entries(classification.get("directCall")):
        if not _root_error_is_name(entry):
            continue
        location = _entry_location(entry)
        if location is None:
            continue
        names = direct.setdefault(location, [])
        functions = entry.get("functions") if isinstance(entry, Mapping) else None
        if isinstance(functions, str):
            functions = [functions]
        if isinstance(functions, (list, tuple)):
            for name in functions:
                if isinstance(name, str) and name not in names:
                    names.append(name)

    upstream: dict[str, list[Any]] = {}
    for entry in _as_entries(classification.get("possibleUpstream")):
        if not _root_error_is_name(entry):
            continue
        location = _entry_location(entry)
        if location is None:
            continue
        roots = upstream.setdefault(location, [])
        raw_roots = entry.get("rootDirectCalls") if isinstance(entry, Mapping) else None
        if isinstance(raw_roots, Mapping):
            raw_roots = [raw_roots]
        if isinstance(raw_roots, (list, tuple)):
            for root in raw_roots:
                if isinstance(root, Mapping):
                    item: Any = copy.deepcopy(dict(root))
                elif isinstance(root, str):
                    item = root
                else:
                    continue
                if item not in roots:
                    roots.append(item)
    return curly, direct, upstream, latent, actual


def _iter_source_pairs(source: Any):
    """Yield ``(location, error_value)`` from the supported error shapes."""

    if source is None:
        return
    if isinstance(source, Mapping):
        nested = source.get("errors")
        if isinstance(nested, (Mapping, list, tuple)):
            yield from _iter_source_pairs(nested)
            return
        for key, value in source.items():
            if isinstance(value, Mapping):
                error_value = value.get("errorValue", value.get("error"))
            else:
                error_value = value
            yield key, error_value
        return
    if isinstance(source, (list, tuple)):
        for item in source:
            if isinstance(item, Mapping):
                error_value = item.get("errorValue", item.get("error"))
                yield _raw_entry_location(item), error_value
            elif isinstance(item, (list, tuple)) and len(item) >= 2:
                yield item[0], item[1]
            elif isinstance(item, str):
                yield item, None


def _error_text(value: Any) -> str:
    if isinstance(value, str):
        return value.strip()
    if value is None:
        return ""
    return str(value).strip()


def _collect_blank_errors(described: Mapping[str, Any]) -> dict[str, list[str]]:
    """Group blank-copy errors by normalized location, preserving duplicates."""

    sources: list[Any] = []
    recalc = described.get("blankRecalculation")
    if isinstance(recalc, Mapping):
        if "errors" in recalc:
            sources.append(recalc.get("errors"))
        elif recalc:
            # Tolerate a caller that puts the address -> error mapping directly here.
            sources.append(recalc)
    elif isinstance(recalc, (list, tuple)):
        sources.append(recalc)
    for key in ("blankRecalcErrors", "blankRecalculationErrors"):
        value = described.get(key)
        if value is not None:
            sources.append(value)

    grouped: dict[str, list[str]] = {}
    seen: set[tuple[str, str]] = set()
    for source in sources:
        for raw_location, raw_error in _iter_source_pairs(source):
            location = _normalize_location(raw_location)
            if location is None:
                if isinstance(raw_location, str) and raw_location.strip():
                    location = raw_location.strip()
                else:
                    location = "<invalid-location>"
            error_value = _error_text(raw_error)
            marker = (location, error_value)
            if marker in seen:
                continue
            seen.add(marker)
            grouped.setdefault(location, []).append(error_value)
    return grouped


def _manual_reason(
    location: str, error_value: str, distinct_errors: list[str], actual: set[str]
) -> str:
    if location in actual:
        return "broken_ref_actual"
    if len(distinct_errors) > 1:
        return "formula_runtime_error"
    if error_value == SIGNOFF_ERROR_VALUE:
        return "unknown_name_error"
    if error_value == "#REF!":
        return "broken_ref_actual"
    return "formula_runtime_error"


def _manual_reason_text(reason: str) -> str:
    return _MANUAL_REASON_TEXT.get(reason, _MANUAL_REASON_TEXT["formula_runtime_error"])


def _signoff_reason_text(reasons: list[str]) -> str:
    parts = [
        _SIGNOFF_REASON_TEXT[reason]
        for reason in reasons
        if reason in _SIGNOFF_REASON_TEXT
    ]
    return "；".join(parts) + "；仅建议作为既有错格签认，不放宽其他任何错误。"


def _add_manual(
    manual: dict[str, dict[str, Any]],
    location: str,
    error_value: str,
    reason: str,
    reason_text: str,
    extra: Mapping[str, Any] | None = None,
) -> None:
    if location in manual:
        return
    entry: dict[str, Any] = {
        "location": location,
        "errorValue": error_value,
        "reason": reason,
        "reasonText": reason_text,
    }
    if extra:
        entry.update(extra)
    manual[location] = entry


def _build_result(path: Path, described: Mapping[str, Any]) -> dict[str, Any]:
    acceptance = described.get("acceptance")
    if not isinstance(acceptance, Mapping):
        acceptance = {}
    raw_status = acceptance.get("status")
    status = raw_status if isinstance(raw_status, str) and raw_status else UNKNOWN_STATUS

    curly, direct, upstream, latent, actual = _collect_root_causes(described)
    blank = _collect_blank_errors(described)
    quote_repaired_copy = described.get("quoteRepairedCopy") is True
    repaired_quotes = set(
        _normalize_location_list(described.get("repairedQuoteLocations"))
    )

    recommended: list[dict[str, Any]] = []
    resolved: list[dict[str, Any]] = []
    manual: dict[str, dict[str, Any]] = {}

    for location, error_values in blank.items():
        distinct = list(dict.fromkeys(error_values))
        error_value = distinct[0] if distinct else ""
        if (
            quote_repaired_copy
            and location in repaired_quotes
            and len(distinct) == 1
            and error_value == SIGNOFF_ERROR_VALUE
            and location not in curly
            and location not in actual
            and location not in latent
            and location not in direct
            and location not in upstream
        ):
            resolved.append(
                {
                    "location": location,
                    "errorValue": SIGNOFF_ERROR_VALUE,
                    "category": "curly_quote_repaired",
                    "reasonText": _RESOLVED_BY_QUOTE_REPAIR_TEXT,
                }
            )
            continue
        reasons: list[str] = []
        # Strict binary split: only a single, proven #NAME? may be recommended.
        if (
            len(distinct) == 1
            and error_value == SIGNOFF_ERROR_VALUE
            and location not in actual
        ):
            if location in curly:
                reasons.append("curly_quote")
            if location in direct:
                reasons.append("external_function_direct")
            if location in upstream:
                reasons.append("external_function_upstream")
        if reasons:
            item: dict[str, Any] = {
                "location": location,
                "errorValue": SIGNOFF_ERROR_VALUE,
                "category": reasons[0],
                "reasons": list(reasons),
                "reasonText": _signoff_reason_text(reasons),
            }
            if location in direct:
                item["externalFunctions"] = list(direct[location])
            if location in upstream:
                item["rootDirectCalls"] = copy.deepcopy(upstream[location])
            recommended.append(item)
        else:
            reason = _manual_reason(location, error_value, distinct, actual)
            _add_manual(
                manual, location, error_value, reason, _manual_reason_text(reason)
            )

    # Hard intercepts: an actual broken reference, even a #NAME? cell that
    # also matches a curly/external root cause, is never signed off.
    for location in sorted(actual - set(blank), key=_location_sort_key):
        _add_manual(
            manual,
            location,
            "#REF!",
            "broken_ref_actual",
            _manual_reason_text("broken_ref_actual"),
        )
    for location in sorted(latent, key=_location_sort_key):
        _add_manual(
            manual,
            location,
            "#REF!",
            "broken_ref_latent",
            _manual_reason_text("broken_ref_latent"),
        )

    delivery = acceptance.get("fullDelivery")
    if isinstance(delivery, Mapping) and delivery.get("passed") is False:
        extra: dict[str, Any] = {"fullDelivery": copy.deepcopy(dict(delivery))}
        blocked_reason = acceptance.get("blockedReason")
        if isinstance(blocked_reason, str) and blocked_reason:
            extra["blockedReason"] = blocked_reason
        known_issues = acceptance.get("knownIssues")
        if known_issues:
            extra["knownIssues"] = copy.deepcopy(known_issues)
        _add_manual(
            manual,
            _FULL_DELIVERY_LOCATION,
            "",
            "full_delivery_blocked",
            _manual_reason_text("full_delivery_blocked"),
            extra=extra,
        )

    manual_list = sorted(
        manual.values(), key=lambda item: _location_sort_key(item["location"])
    )
    blocked_locations = set(manual)
    resolved = [
        item for item in resolved if item["location"] not in blocked_locations
    ]
    resolved.sort(key=lambda item: _location_sort_key(item["location"]))
    recommended = [
        item for item in recommended if item["location"] not in blocked_locations
    ]
    recommended.sort(key=lambda item: _location_sort_key(item["location"]))

    accepted = [
        {"location": item["location"], "errorValue": item["errorValue"]}
        for item in recommended
    ]
    can_clear = (
        bool(recommended) and not manual_list and status != "full-passed"
    )

    template_id = described.get("templateId") or acceptance.get("templateId")
    code = described.get("code") or acceptance.get("code")
    name = described.get("name") or acceptance.get("name")

    return {
        "command": COMMAND,
        "passed": True,
        "exitCode": 0,
        "template": str(path),
        "templateId": template_id,
        "code": code,
        "name": name,
        "status": status,
        "quoteRepairedCopy": quote_repaired_copy,
        "blankErrorCount": len(blank),
        "recommendedSignoff": recommended,
        "acceptedExistingErrors": accepted,
        "manualReviewRequired": manual_list,
        "resolvedByQuoteRepair": resolved,
        "canClearWithSignoffOnly": can_clear,
        "verifySnippet": {
            "allowExistingPlaceholders": True,
            "acceptedExistingErrors": copy.deepcopy(accepted),
        },
        "safetyNote": SAFETY_NOTE,
        "failures": [],
    }


def _failure(
    template: str,
    failure_type: str,
    message: str,
    *,
    exit_code: int = 2,
) -> dict[str, Any]:
    return {
        "command": COMMAND,
        "passed": False,
        "exitCode": exit_code,
        "template": template,
        "templateId": None,
        "code": None,
        "name": None,
        "status": None,
        "quoteRepairedCopy": False,
        "blankErrorCount": 0,
        "recommendedSignoff": [],
        "acceptedExistingErrors": [],
        "manualReviewRequired": [],
        "resolvedByQuoteRepair": [],
        "canClearWithSignoffOnly": False,
        "verifySnippet": {
            "allowExistingPlaceholders": False,
            "acceptedExistingErrors": [],
        },
        "safetyNote": SAFETY_NOTE,
        "failures": [{"type": failure_type, "message": message}],
    }


def describe(template: str) -> dict[str, Any]:
    """Read-only description indirection (kept patchable for callers/tests)."""

    return subjects.describe(template)


def suggest_signoff(template: str | Path) -> dict[str, Any]:
    """Return read-only signoff suggestions for proven blank-template errors."""

    if template is None or (isinstance(template, str) and not template.strip()):
        return _failure(
            "", "template_missing", "缺少 --template 参数，无法给出签认建议。"
        )
    try:
        path = Path(template).expanduser()
    except TypeError as exc:
        return _failure(
            str(template), "template_invalid", f"模板路径无效：{exc}"
        )
    display = str(path)
    try:
        exists = path.exists()
        is_file = path.is_file()
    except OSError as exc:
        return _failure(display, "template_invalid", f"无法访问模板路径：{exc}")
    if not exists:
        return _failure(
            display, "template_not_found", f"模板文件不存在：{display}"
        )
    if not is_file:
        return _failure(
            display, "template_invalid", f"模板路径不是文件：{display}"
        )
    suffix = path.suffix.lower()
    if suffix not in SUPPORTED_SUFFIXES:
        return _failure(
            display,
            "unsupported_template",
            f"不支持的模板类型：{suffix or '无扩展名'}；仅支持 .xlsx / .xlsm 只读预检。",
        )
    try:
        described = describe(str(path))
    except _FillError as exc:
        return _failure(display, exc.failure_type, exc.message)
    except Exception as exc:  # keep a canonical JSON payload for automation
        return _failure(
            display,
            "preflight_signoff_failed",
            f"只读预检失败：{type(exc).__name__}: {exc}",
        )
    if not isinstance(described, Mapping):
        return _failure(
            display,
            "preflight_signoff_failed",
            "只读预检返回结构无效：期望对象。",
        )
    return _build_result(path, described)


def _batch_argument_failure(failure_type: str, message: str) -> dict[str, Any]:
    return {
        "command": "preflight-signoff-batch",
        "passed": False,
        "exitCode": 2,
        "total": 0,
        "passedCount": 0,
        "failedCount": 0,
        "canClearWithSignoffOnlyCount": 0,
        "repairedAlreadyClearCount": 0,
        "fullPassedCount": 0,
        "manualReviewCount": 0,
        "results": [],
        "failures": [{"type": failure_type, "message": message}],
        "elapsedMs": 0,
    }


def suggest_signoff_batch(templates: Sequence[str | Path]) -> dict[str, Any]:
    """Run the read-only signoff preflight over multiple templates in order."""

    started = time.perf_counter()
    if (
        templates is None
        or isinstance(templates, (str, bytes))
        or not isinstance(templates, Sequence)
        or len(templates) == 0
    ):
        payload = _batch_argument_failure(
            "preflight_signoff_batch_empty",
            "templates 必须是非空模板路径数组。",
        )
        payload["elapsedMs"] = int((time.perf_counter() - started) * 1000)
        return payload

    results: list[dict[str, Any]] = []
    for template in templates:
        try:
            result = suggest_signoff(template)
        except Exception as exc:  # isolate every template's failure
            result = _failure(
                str(template),
                "preflight_signoff_failed",
                f"只读预检失败：{type(exc).__name__}: {exc}",
            )
        if not isinstance(result, Mapping):
            result = _failure(
                str(template),
                "preflight_signoff_failed",
                "只读预检返回结构无效：期望对象。",
            )
        results.append(result if isinstance(result, dict) else dict(result))

    total = len(results)
    passed_results = [item for item in results if item.get("passed")]
    passed_count = len(passed_results)
    failed_count = total - passed_count
    can_clear_count = sum(
        1
        for item in passed_results
        if item.get("canClearWithSignoffOnly") is True
    )
    repaired_already_clear_count = sum(
        1
        for item in passed_results
        if item.get("quoteRepairedCopy") is True
        and bool(item.get("resolvedByQuoteRepair"))
        and not item.get("recommendedSignoff")
        and not item.get("manualReviewRequired")
    )
    full_passed_count = sum(
        1 for item in passed_results if item.get("status") == "full-passed"
    )
    manual_review_count = sum(
        1 for item in passed_results if bool(item.get("manualReviewRequired"))
    )
    passed = failed_count == 0 and total > 0
    return {
        "command": "preflight-signoff-batch",
        "passed": passed,
        "exitCode": 0 if passed else 2,
        "total": total,
        "passedCount": passed_count,
        "failedCount": failed_count,
        "canClearWithSignoffOnlyCount": can_clear_count,
        "repairedAlreadyClearCount": repaired_already_clear_count,
        "fullPassedCount": full_passed_count,
        "manualReviewCount": manual_review_count,
        "results": results,
        "failures": [],
        "elapsedMs": int((time.perf_counter() - started) * 1000),
    }


def _normalize_template_arg(raw: Any) -> list[Any]:
    if raw is None:
        return []
    if isinstance(raw, (str, Path)):
        return [raw] if str(raw).strip() != "" else []
    if isinstance(raw, Sequence) and not isinstance(raw, (bytes, bytearray)):
        return [
            item
            for item in raw
            if item is not None
            and (not isinstance(item, str) or item.strip() != "")
        ]
    return [raw]


def _load_signoff_manifest(
    manifest: Any,
) -> tuple[list[str] | None, dict[str, Any] | None]:
    """Return manifest template paths resolved against the manifest directory."""

    try:
        manifest_path = Path(str(manifest)).expanduser().resolve()
    except Exception as exc:
        return None, _batch_argument_failure(
            "preflight_signoff_manifest_invalid",
            f"无法解析 manifest 路径：{exc}",
        )
    if not manifest_path.is_file():
        return None, _batch_argument_failure(
            "preflight_signoff_manifest_missing",
            f"manifest 文件不存在：{manifest_path}",
        )
    try:
        with manifest_path.open("r", encoding="utf-8-sig") as handle:
            raw = json.load(handle)
    except Exception as exc:
        return None, _batch_argument_failure(
            "preflight_signoff_manifest_invalid",
            f"无法读取 signoff manifest：{exc}",
        )

    if isinstance(raw, Mapping):
        if "templates" in raw:
            raw_entries = raw.get("templates")
        elif "jobs" in raw:
            raw_entries = raw.get("jobs")
        else:
            return None, _batch_argument_failure(
                "preflight_signoff_manifest_invalid",
                "manifest 顶层对象必须包含 templates 或 jobs 数组。",
            )
        if not isinstance(raw_entries, list):
            return None, _batch_argument_failure(
                "preflight_signoff_manifest_invalid",
                "manifest 的 templates / jobs 必须是数组。",
            )
    elif isinstance(raw, list):
        raw_entries = raw
    else:
        return None, _batch_argument_failure(
            "preflight_signoff_manifest_invalid",
            "manifest 顶层必须是对象或数组。",
        )

    base_dir = manifest_path.parent
    templates: list[str] = []
    for index, entry in enumerate(raw_entries):
        if isinstance(entry, str):
            text = entry.strip()
        elif isinstance(entry, Mapping):
            value = entry.get("template")
            text = value.strip() if isinstance(value, str) else ""
        else:
            text = ""
        if not text:
            return None, _batch_argument_failure(
                "preflight_signoff_manifest_invalid",
                f"manifest 第 {index + 1} 项缺少有效的 template 路径。",
            )
        try:
            path = Path(text).expanduser()
            if not path.is_absolute():
                path = base_dir / path
            resolved = path.resolve()
        except Exception as exc:
            return None, _batch_argument_failure(
                "preflight_signoff_manifest_invalid",
                f"manifest 第 {index + 1} 项 template 路径无效：{exc}",
            )
        templates.append(str(resolved))
    return templates, None


def suggest_signoff_from_args(args: Any) -> dict[str, Any]:
    """Adapter for an argparse.Namespace (or mapping) carrying templates.

    A single ``--template`` (string or one-element list) without ``--manifest``
    keeps the original single-template contract.  Repeated ``--template`` or a
    ``--manifest`` route to :func:`suggest_signoff_batch`.
    """

    if isinstance(args, Mapping):
        raw_templates = args.get("template")
        manifest = args.get("manifest")
    else:
        raw_templates = getattr(args, "template", None)
        manifest = getattr(args, "manifest", None)

    templates = _normalize_template_arg(raw_templates)
    has_manifest = manifest is not None and str(manifest).strip() != ""
    if not has_manifest:
        if len(templates) == 0:
            return suggest_signoff(None)
        if len(templates) == 1:
            return suggest_signoff(templates[0])
        return suggest_signoff_batch(templates)

    manifest_templates, failure = _load_signoff_manifest(manifest)
    if failure is not None:
        return failure
    assert manifest_templates is not None
    return suggest_signoff_batch(list(templates) + manifest_templates)
