"""Pure assessment aggregation for subject/expense fill results.

The external verifier and the fill pipeline already report their individual
checks.  This module turns those facts into one fail-closed report without
reading templates, Excel, or the network.  It is a reporting layer: only an
explicit strict gate (``--require-tie`` or ``verify.requireTie``) may turn a
passing run into a failure.

State vocabulary (deliberately small and stable):

* ``passed`` / ``failed`` / ``not_evaluated`` / ``skipped`` / ``deferred`` /
  ``error`` for individual steps;
* ``clean`` / ``attention_required`` / ``partial`` / ``degraded`` /
  ``not_evaluated`` for the aggregate status.

Unknown input is never treated as a pass.  An unknown coverage status or a
malformed verification object becomes an ``error`` step and degrades the
aggregate.  An explicit acceptance (for example a profile-confirmed period) is
kept as ``accepted=true`` and never rewrites a failed or unevaluated step into
``passed``.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Mapping, Sequence
from typing import Any


SCHEMA = "wqf.assessment.v1"
STEP_STATUSES = (
    "passed",
    "failed",
    "not_evaluated",
    "skipped",
    "deferred",
    "error",
)

# Coverage keys are classified once here.  Unknown keys are treated as
# required evidence by the builder (fail-closed), so a future key cannot
# silently drop out of the gate.
COVERAGE_A_KEYS = frozenset(
    {
        "template_fingerprint",
        "input_region",
        "ledger_row_tieout",
        "journal_code_scope",
        "period_upper_bound",
        "source_cell_validity",
    }
)
COVERAGE_B_KEYS = frozenset({"period_scope", "period_year"})
COVERAGE_B_ACCEPTORS = {
    "period_scope": "confirm.periodEnd",
    "period_year": "confirm.year",
}
COVERAGE_C_KEYS = frozenset({"label_semantics", "unselected_rows"})
COVERAGE_DEFERRED_KEYS = frozenset({"post_fill_recalculation"})

COVERAGE_TITLES = {
    "template_fingerprint": "模板 SHA-256 与登记清单一致",
    "input_region": "只使用已登记的空白输入区",
    "ledger_row_tieout": "选中余额行期初+借-贷=期末",
    "journal_code_scope": "指定序时账编码全部出现",
    "period_upper_bound": "序时账月/日不晚于截止日",
    "source_cell_validity": "来源格存在、非空、非公式、非错误",
    "period_scope": "来源期间与目录对照",
    "period_year": "序时账年份独立确认",
    "label_semantics": "模板项目标签与来源名称的语义匹配",
    "unselected_rows": "未选中行与未登记区域",
    "post_fill_recalculation": "填后重算、公式保真与独立审核",
}

COVERAGE_ASSERTIONS = {
    "template_fingerprint": "existence",
    "input_region": "existence",
    "ledger_row_tieout": "accuracy",
    "journal_code_scope": "completeness",
    "period_upper_bound": "cutoff",
    "source_cell_validity": "traceability",
    "period_scope": "cutoff",
    "period_year": "cutoff",
    "label_semantics": "classification",
    "unselected_rows": "completeness",
    "post_fill_recalculation": "accuracy",
}

VERIFY_REQUIRED = ("formulaPreservation", "excelErrors", "sumRanges")
VERIFY_TITLES = {
    "formulaPreservation": "公式保真",
    "vbaMacro": "VBA 宏保留",
    "excelErrors": "Excel 错误格",
    "sumRanges": "SUM 范围完整",
    "placeholders": "模板占位符",
    "staleYear": "旧年份残留",
    "cutoffTrailingDates": "截止日之后的数据行日期",
    "tieout": "勾稽核平",
}
VERIFY_ASSERTIONS = {
    "formulaPreservation": "traceability",
    "vbaMacro": "existence",
    "excelErrors": "accuracy",
    "sumRanges": "completeness",
    "placeholders": "completeness",
    "staleYear": "cutoff",
    "cutoffTrailingDates": "cutoff",
    "tieout": "accuracy",
}

_PLACEHOLDER_SKIP_WARNING = "excel_expense_placeholders_skipped"
_ERROR_FAILURE_MARKERS = (
    "unexpected_error",
    "_exception",
    "output_invalid",
    "parsingerror",
    "parse_error",
)


def _text(value: Any, *, limit: int = 300) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    return text[:limit]


def _numeric_counts(value: Any) -> dict[str, int]:
    if not isinstance(value, Mapping):
        return {}
    counts: dict[str, int] = {}
    for key in ("rowsChecked", "failureCount", "errorCount", "hitCount", "checkedCount"):
        item = value.get(key)
        if type(item) is int and item >= 0:
            counts[key] = item
    return counts


def _step(
    step_id: str,
    *,
    stage: str,
    title: str,
    assertion: str,
    source: str,
    status: str,
    required: bool = False,
    severity: str | None = None,
    accepted: bool = False,
    accepted_by: str | None = None,
    counts: Mapping[str, int] | None = None,
    detail: str = "",
    boundary: bool = False,
    deferred_to: Sequence[str] | None = None,
) -> dict[str, Any]:
    if status not in STEP_STATUSES:
        status = "error"
    step: dict[str, Any] = {
        "id": step_id,
        "stage": stage,
        "title": title,
        "assertion": assertion,
        "source": source,
        "status": status,
        "required": bool(required),
        "severity": severity,
        "accepted": bool(accepted),
        "counts": dict(counts or {}),
        "detail": _text(detail),
        "boundary": bool(boundary),
    }
    if accepted and accepted_by:
        step["acceptedBy"] = accepted_by
    if deferred_to:
        step["deferredTo"] = list(deferred_to)
    return step


def _status_of(steps: Sequence[Mapping[str, Any]]) -> str:
    if any(step.get("status") == "error" for step in steps):
        return "degraded"
    blocking_failed = any(
        step.get("status") == "failed" and step.get("accepted") is not True
        for step in steps
    )
    if blocking_failed:
        return "attention_required"
    blocking_unresolved = any(
        step.get("required") is True
        and step.get("accepted") is not True
        and step.get("status") in ("not_evaluated", "skipped")
        for step in steps
    )
    if blocking_unresolved:
        return "partial"
    # An accepted failure is still an evaluated step: it carries an explicit
    # human decision and appears in ``exceptions``.  Only a report with no
    # evaluated evidence at all falls back to ``not_evaluated``.
    if not any(
        step.get("status") in ("passed", "failed") for step in steps
    ):
        return "not_evaluated"
    return "clean"


def _infer_phase(result: Mapping[str, Any]) -> str:
    if result.get("dryRun") is True:
        return "plan"
    fill = result.get("fill")
    attempted = isinstance(fill, Mapping) and fill.get("attempted") is True
    verification = result.get("verification")
    if not attempted and verification is None:
        return "plan"
    return "complete"


def _issue_step(
    steps: list[dict[str, Any]], step_id: str, *, stage: str, title: str,
    source: str, detail: str, status: str = "error", required: bool = True,
    severity: str | None = "high", assertion: str = "traceability",
    **extra: Any,
) -> None:
    """Append one assessment step using shared defaults and overrides."""

    steps.append(_step(
        step_id, stage=stage, title=title, assertion=assertion, source=source,
        status=status, required=required, severity=severity, detail=detail,
        **extra,
    ))


def _plan_issue(steps: list[dict[str, Any]], step_id: str, **fields: Any) -> None:
    _issue_step(steps, step_id, stage="plan", **fields)


def _verify_issue(steps: list[dict[str, Any]], step_id: str, **fields: Any) -> None:
    _issue_step(steps, step_id, stage="verify", **fields)


def _result_issue(steps: list[dict[str, Any]], step_id: str, **fields: Any) -> None:
    _issue_step(steps, step_id, stage="result", **fields)


def _warning_types(result: Mapping[str, Any]) -> set[str]:
    items = result.get("warnings")
    if not isinstance(items, list):
        return set()
    return {
        item.get("type")
        for item in items
        if isinstance(item, Mapping) and isinstance(item.get("type"), str)
    }


def _add_plan_steps(
    result: Mapping[str, Any], steps: list[dict[str, Any]], *, strict: bool
) -> None:
    kind = _text(result.get("kind") or "excel") or "excel"
    warning_types = _warning_types(result)
    allow_plan_failures = kind == "expense" and (
        "excel_expense_checks_not_all_passed" in warning_types)
    allow_uncertain = kind == "expense" and (
        "excel_expense_uncertain_mappings" in warning_types)
    plan = result.get("plan")
    if plan is None:
        _plan_issue(
            steps, "plan", title="填写计划", source="plan",
            status="not_evaluated", detail="结果中没有可核验的填写计划。",
        )
        return
    if not isinstance(plan, Mapping):
        _plan_issue(
            steps, "plan", title="填写计划", source="plan",
            detail="填写计划结构异常。",
        )
        return

    _add_plan_checks(steps, plan, kind=kind,
                     allow_plan_failures=allow_plan_failures)
    _add_plan_uncertainty(steps, plan, kind=kind, allow_uncertain=allow_uncertain)
    _add_plan_coverage(steps, plan, kind=kind, strict=strict)


def _add_plan_checks(
    steps: list[dict[str, Any]], plan: Mapping[str, Any], *,
    kind: str, allow_plan_failures: bool,
) -> None:
    checks = plan.get("checks")
    if checks is None:
        checks = []
    if not isinstance(checks, list):
        _plan_issue(
            steps, f"plan.{kind}.checks", title="计划自检",
            source="plan.checks", detail="计划自检不是数组。",
        )
        checks = []
    for index, item in enumerate(checks):
        _append_plan_check(steps, kind=kind, index=index, item=item,
                           allow_plan_failures=allow_plan_failures)


def _append_plan_check(
    steps: list[dict[str, Any]], *, kind: str, index: int, item: Any,
    allow_plan_failures: bool,
) -> None:
    step_id = f"plan.{kind}.check.{index}"
    source = f"plan.checks[{index}]"
    if not isinstance(item, Mapping):
        _plan_issue(
            steps, step_id, title="计划自检", source=source,
            detail="计划自检条目结构异常。",
        )
        return
    ok = item.get("ok")
    if type(ok) is not bool:
        status = "error"
        detail = "计划自检结果不是布尔值。"
    elif ok:
        status = "passed"
        detail = ""
    else:
        status = "failed"
        detail = "计划自检未通过。"
    accepted = status == "failed" and allow_plan_failures
    if accepted:
        detail = "计划自检未通过；已按 --allow-expense-warnings 接受。"
    _plan_issue(
        steps, step_id, title=_text(item.get("label")) or "计划自检",
        source=source, status=status,
        severity=None if status == "passed" else "high",
        accepted=accepted, accepted_by=(
            "--allow-expense-warnings" if accepted else None),
        detail=detail,
    )


def _add_plan_uncertainty(
    steps: list[dict[str, Any]], plan: Mapping[str, Any], *,
    kind: str, allow_uncertain: bool,
) -> None:
    uncertain = plan.get("uncertainMappings")
    if type(uncertain) is int and uncertain > 0:
        _plan_issue(
            steps, f"plan.{kind}.uncertainMappings",
            title="低置信度归属待确认", assertion="classification",
            source="plan.uncertainMappings", status="failed",
            accepted=allow_uncertain,
            accepted_by="--allow-expense-warnings" if allow_uncertain else None,
            counts={"uncertain": uncertain},
            detail=(
                "计划仍包含低置信度归属；已按 --allow-expense-warnings 接受。"
                if allow_uncertain
                else "计划仍包含低置信度归属；不能把本次结果当作清洁绑定。"
            ),
        )


def _add_plan_coverage(
    steps: list[dict[str, Any]], plan: Mapping[str, Any], *,
    kind: str, strict: bool,
) -> None:
    coverage = plan.get("coverage")
    if not isinstance(coverage, Mapping):
        # Expense plans (from the Node adapter) do not have coverage.  A
        # subject plan, however, must carry its plan coverage.
        if kind == "subject":
            _plan_issue(
                steps, f"plan.{kind}.coverage", title="计划覆盖说明",
                source="plan.coverage", status="not_evaluated",
                detail="subject 计划缺少 coverage 说明。",
            )
        if coverage is not None:
            _plan_issue(
                steps, f"plan.{kind}.coverage", title="计划覆盖说明",
                source="plan.coverage", detail="计划 coverage 结构异常。",
            )
        return

    coverage_checks = coverage.get("checks")
    if coverage_checks is None:
        coverage_checks = []
    if not isinstance(coverage_checks, list):
        _plan_issue(
            steps, f"plan.{kind}.coverage", title="计划覆盖说明",
            source="plan.coverage.checks",
            detail="计划 coverage.checks 不是数组。",
        )
        return
    if not coverage_checks and kind == "subject":
        _plan_issue(
            steps, f"plan.{kind}.coverage", title="计划覆盖说明",
            source="plan.coverage.checks", status="not_evaluated",
            detail="subject 计划 coverage 为空。",
        )

    for index, item in enumerate(coverage_checks):
        _append_plan_coverage_check(steps, kind=kind, index=index,
                                     item=item, strict=strict)

    if kind == "subject":
        _append_subject_coverage_mode_steps(steps, coverage, coverage_checks,
                                             kind=kind, strict=strict)


def _append_plan_coverage_check(
    steps: list[dict[str, Any]], *, kind: str, index: int, item: Any,
    strict: bool,
) -> None:
    source = f"plan.coverage.checks[{index}]"
    if not isinstance(item, Mapping):
        _plan_issue(
            steps, f"plan.{kind}.coverage.{index}", title="计划覆盖说明",
            source=source, detail="计划 coverage 条目结构异常。",
        )
        return
    key = _text(item.get("key")) or f"check_{index}"
    raw_status = item.get("status")
    if raw_status not in ("passed", "failed", "not_evaluated", "skipped"):
        status = "error"
        detail = "coverage 状态未知。"
    else:
        status = raw_status
        detail = _text(item.get("note"))
    boundary = key in COVERAGE_C_KEYS
    requested_acceptance = item.get("accepted") is True
    raw_accepted_by = item.get("acceptedBy")
    accepted_by = _text(raw_accepted_by) or None
    # Only the B-class period assumptions can be accepted, and only by a
    # named human confirmation.  An unknown or A-class acceptance must not
    # silently turn required evidence into a clean result.
    accepted = (
        requested_acceptance and key in COVERAGE_B_KEYS
        and status in ("not_evaluated", "skipped")
        and isinstance(raw_accepted_by, str) and accepted_by is not None
        and accepted_by == COVERAGE_B_ACCEPTORS.get(key)
    )
    if requested_acceptance and not accepted:
        detail = (detail + "；" if detail else "") + (
            "accepted 未生效：仅 B 类未判定项且须由对应 confirm 项具名接受。"
        )
    deferred = key in COVERAGE_DEFERRED_KEYS and status != "failed"
    if deferred:
        status = "deferred"
        detail = detail or "计划阶段不评估，交由填后审核步骤承接。"
        required = False
    elif key in COVERAGE_C_KEYS:
        required = False
    elif key in COVERAGE_B_KEYS:
        required = bool(strict)
    else:
        # A-class keys and unknown future keys are both required.
        required = True
    _plan_issue(
        steps, f"plan.{kind}.coverage.{key}",
        title=COVERAGE_TITLES.get(key, key),
        assertion=COVERAGE_ASSERTIONS.get(key, "traceability"),
        source=source, status=status, required=required,
        severity=(None if status == "passed" else
                  ("high" if status in ("failed", "error") else "medium")),
        accepted=accepted,
        accepted_by=accepted_by,
        counts=_numeric_counts(item), detail=detail,
        boundary=boundary,
        deferred_to=(
            ["verify.formulaPreservation", "verify.excelErrors", "verify.sumRanges"]
            if deferred else None
        ),
    )


def _append_subject_coverage_mode_steps(
    steps: list[dict[str, Any]], coverage: Mapping[str, Any],
    coverage_checks: Sequence[Any], *, kind: str, strict: bool,
) -> None:
    mode = _text(coverage.get("mode"))
    expected_required = {"template_fingerprint", "input_region"}
    expected_b = set()
    if mode == "balance":
        expected_required.add("ledger_row_tieout")
        expected_b.add("period_scope")
    elif mode == "journal":
        expected_required.update({"journal_code_scope", "period_upper_bound"})
        expected_b.add("period_year")
    elif mode == "fields":
        expected_required.add("source_cell_validity")
        expected_b.add("period_scope")
    else:
        _plan_issue(
            steps, f"plan.{kind}.coverage.mode", title="计划覆盖模式",
            source="plan.coverage.mode",
            detail="计划 coverage 未提供有效的 balance/journal/fields 模式。",
        )
    seen = {_text(item.get("key")) for item in coverage_checks
            if isinstance(item, Mapping)}
    for key in sorted(expected_required - seen):
        _append_missing_coverage_key(
            steps, kind=kind, key=key, required=True, severity="high",
            detail="计划 coverage 缺少该模式的必需项。",
        )
    for key in sorted(expected_b - seen):
        _append_missing_coverage_key(
            steps, kind=kind, key=key, required=bool(strict),
            severity="high" if strict else "medium",
            detail="计划 coverage 缺少该模式的期间项。",
        )


def _append_missing_coverage_key(
    steps: list[dict[str, Any]], *, kind: str, key: str,
    required: bool, severity: str, detail: str,
) -> None:
    _plan_issue(
        steps, f"plan.{kind}.coverage.{key}", title=COVERAGE_TITLES[key],
        assertion=COVERAGE_ASSERTIONS[key],
        source="plan.coverage.checks", status="not_evaluated",
        required=required, severity=severity, detail=detail,
    )


def _verification_excused(
    name: str, effective: Mapping[str, Any] | None,
) -> tuple[bool, str | None]:
    if effective is None or effective.get("passed") is not True:
        return False, None
    if name == "excelErrors":
        accepted = effective.get("acceptedExistingErrors")
        if isinstance(accepted, list) and accepted:
            return True, "profile.verify.acceptedExistingErrors"
        return False, None
    if name == "placeholders":
        count = effective.get("unchangedPlaceholderCount")
        if type(count) is int and count > 0:
            return True, "verify.allowExistingPlaceholders"
        return False, None
    return False, None


def _effective_structure_problems(effective: Mapping[str, Any]) -> list[str]:
    """Type-check the effective verifier summary before trusting its flags."""

    problems: list[str] = []
    if type(effective.get("passed")) is not bool:
        problems.append("passed 缺失或不是布尔值")
    if type(effective.get("exitCodeConsistent")) is not bool:
        problems.append("exitCodeConsistent 缺失或不是布尔值")
    hard_failures = effective.get("hardCheckFailures")
    if not isinstance(hard_failures, list) or not all(
        isinstance(item, str) for item in hard_failures
    ):
        problems.append("hardCheckFailures 不是字符串数组")
    for key in ("remainingFailureCount", "malformedFailureCount",
                "formulaModifiedWarningCount"):
        value = effective.get(key)
        if type(value) is not int or value < 0:
            problems.append(f"{key} 缺失或不是非负整数")
    return problems


def _append_verify_effective_error(
    steps: list[dict[str, Any]], detail: str,
) -> None:
    _verify_issue(
        steps, "verify.effective", title="审核有效结论",
        assertion="accuracy", source="verificationEffective", detail=detail,
    )


def _add_verification_steps(
    result: Mapping[str, Any], steps: list[dict[str, Any]], *, phase: str,
) -> None:
    verification = result.get("verification")
    effective = result.get("verificationEffective")
    effective_map = effective if isinstance(effective, Mapping) else None
    placeholder_skipped = _PLACEHOLDER_SKIP_WARNING in _warning_types(result)

    if verification is None:
        if effective is not None:
            _append_verify_effective_error(steps, "没有独立审核报告，却存在审核有效结论。")
        if phase == "complete":
            _verify_issue(
                steps, "verify.independentAudit", title="独立填后审核",
                source="verification", status="not_evaluated",
                detail="本结果没有独立审核记录，不能据此认为已 tie。",
            )
        return
    if effective is not None and not isinstance(effective, Mapping):
        _append_verify_effective_error(steps, "verificationEffective 结构异常。")
    if not isinstance(verification, Mapping):
        _verify_issue(
            steps, "verify", title="独立填后审核", source="verification",
            detail="审核报告结构异常。",
        )
        return
    if verification.get("parseError") is True:
        _verify_issue(
            steps, "verify.parse", title="审核报告解析",
            source="verification.parseError", detail="审核报告无法解析。",
        )
        return

    raw_checks = verification.get("checks")
    if not isinstance(raw_checks, Mapping):
        _verify_issue(
            steps, "verify.checks", title="审核检查项",
            source="verification.checks",
            detail="审核检查项缺失或结构异常。",
        )
        raw_checks = {}

    failed_verification = _append_verification_checks(
        steps, raw_checks, effective_map=effective_map,
        placeholder_skipped=placeholder_skipped,
    )

    raw_passed = verification.get("passed")
    if type(raw_passed) is not bool:
        _verify_issue(
            steps, "verify.outcome", title="审核总体结论",
            assertion="accuracy", source="verification.passed",
            detail="审核报告缺少可判定的总体结论（passed 不是布尔值）。",
        )
    if effective is None:
        _append_verify_effective_error(steps, "有独立审核报告，但缺少审核有效结论。")

    if effective_map is not None:
        _append_effective_verification_step(steps, effective_map)
    elif raw_passed is False and failed_verification == 0:
        _verify_issue(
            steps, "verify.outcome", title="审核总体结论",
            assertion="accuracy", source="verification.passed",
            status="failed",
            detail="审核报告总体未通过，但没有可归因的检查项。",
        )


def _append_verification_checks(
    steps: list[dict[str, Any]], raw_checks: Mapping[str, Any], *,
    effective_map: Mapping[str, Any] | None, placeholder_skipped: bool,
) -> int:
    required_names = list(VERIFY_REQUIRED) + ["placeholders"]
    ordered_names = list(required_names)
    for name in raw_checks:
        if isinstance(name, str) and name not in ordered_names:
            ordered_names.append(name)

    failed = 0
    for name in ordered_names:
        failed += _append_verification_check(
            steps, raw_checks, name=name, required=name in required_names,
            effective_map=effective_map, placeholder_skipped=placeholder_skipped,
        )
    return failed


def _append_verification_check(
    steps: list[dict[str, Any]], raw_checks: Mapping[str, Any], *,
    name: str, required: bool,
    effective_map: Mapping[str, Any] | None, placeholder_skipped: bool,
) -> int:
    title = VERIFY_TITLES.get(name, name)
    assertion = VERIFY_ASSERTIONS.get(name, "traceability")
    source = f"verification.checks.{name}"
    if name not in raw_checks:
        if name == "placeholders" and placeholder_skipped:
            _verify_issue(
                steps, f"verify.{name}", title=title, assertion=assertion,
                source=source, status="skipped",
                detail="模板占位符检查被配置跳过；这不等于已核验。",
            )
        else:
            _verify_issue(
                steps, f"verify.{name}", title=title, assertion=assertion,
                source=source, status="not_evaluated", required=required,
                severity="high" if required else "medium",
                detail="必需或已报告的审核检查项缺失。",
            )
        return 0

    check = raw_checks.get(name)
    if not isinstance(check, Mapping):
        _verify_issue(
            steps, f"verify.{name}", title=title, assertion=assertion,
            source=source, required=required,
            detail="审核检查项结构异常。",
        )
        return 1

    checked = check.get("checked")
    passed = check.get("passed")
    failed = 0
    if checked is True and passed is True:
        status = "passed"
        accepted = False
        accepted_by = None
        detail = "审核检查通过。"
    elif checked is True and passed is False:
        status = "failed"
        accepted, accepted_by = _verification_excused(name, effective_map)
        detail = "审核检查未通过。"
        if not accepted:
            failed = 1
    elif checked is True:
        status = "error"
        accepted = False
        accepted_by = None
        detail = "审核检查结论不是布尔值。"
        failed = 1
    else:
        status = "not_evaluated"
        accepted = False
        accepted_by = None
        detail = "审核检查未标记为已执行。"
        # Required-but-unchecked names still block through the required
        # flag.  Optional checks that were not needed don't.
        if required:
            failed = 1

    _verify_issue(
        steps, f"verify.{name}", title=title, assertion=assertion,
        source=source, status=status, required=required,
        severity=None if status == "passed" else "high",
        accepted=accepted, accepted_by=accepted_by,
        counts=_numeric_counts(check), detail=detail,
    )
    return failed


def _append_effective_verification_step(
    steps: list[dict[str, Any]], effective_map: Mapping[str, Any],
) -> None:
    structure_problems = _effective_structure_problems(effective_map)
    effective_passed = effective_map.get("passed")
    malformed = effective_map.get("malformedFailureCount")
    inconsistent_exit = effective_map.get("exitCodeConsistent") is False
    hard_failures = effective_map.get("hardCheckFailures")
    remaining = effective_map.get("remainingFailureCount")
    formula_modified = effective_map.get("formulaModifiedWarningCount")
    error_detail: str | None = None
    if structure_problems:
        error_detail = "审核有效结论结构异常：" + "；".join(structure_problems)
    elif type(malformed) is int and malformed > 0:
        error_detail = "审核报告包含无法解析的 failures 条目。"
    elif inconsistent_exit:
        error_detail = "审核进程退出码与审核报告结论不一致。"
    elif effective_passed is True and isinstance(hard_failures, list) and hard_failures:
        error_detail = "有效结论为通过，但仍报告审核硬门禁失败。"
    elif effective_passed is True and type(remaining) is int and remaining > 0:
        error_detail = "有效结论为通过，但仍存在未解决失败。"
    elif (effective_passed is True and type(formula_modified) is int
          and formula_modified > 0):
        error_detail = "有效结论为通过，但仍存在公式被修改的警告。"
    if error_detail is not None:
        status, detail = "error", error_detail
    elif effective_passed is True:
        return
    else:
        status, detail = "failed", "审核有效结论未通过。"

    effective_counts = {
        "remainingFailureCount": remaining,
        "formulaModifiedWarningCount": formula_modified,
        "malformedFailureCount": malformed,
    }
    if isinstance(hard_failures, list):
        effective_counts["hardCheckFailures"] = len(hard_failures)
    _verify_issue(
        steps, "verify.effective", title="审核有效结论",
        assertion="accuracy", source="verificationEffective", status=status,
        counts={
            key: value for key, value in effective_counts.items()
            if type(value) is int
        },
        detail=detail,
    )

def _add_failure_step(
    result: Mapping[str, Any], steps: list[dict[str, Any]],
) -> list[Any]:
    raw = result.get("failures")
    if raw is None:
        return []
    if not isinstance(raw, list):
        _result_issue(
            steps, "result.failures", title="失败项", source="failures",
            detail="failures 不是数组。",
        )
        return []
    if not raw:
        return raw
    types: Counter[str] = Counter()
    error_happened = False
    for item in raw:
        if isinstance(item, Mapping):
            failure_type = _text(item.get("type")) or "unknown_failure"
        else:
            failure_type = "malformed_failure"
            error_happened = True
        types[failure_type] += 1
        lowered = failure_type.lower()
        if any(marker in lowered for marker in _ERROR_FAILURE_MARKERS):
            error_happened = True
    _result_issue(
        steps, "result.failures", title="失败项", source="failures",
        status="error" if error_happened else "failed",
        counts={
            "total": len(raw),
            **{f"type:{key}": value for key, value in sorted(types.items())},
        },
        detail="失败类型：" + "、".join(sorted(types)),
    )
    return raw


def build_assessment(
    result: Mapping[str, Any], *, phase: str | None = None,
    strict: bool = False,
) -> dict[str, Any]:
    """Build a fail-closed assessment from one public fill result.

    ``result`` is expected to be the already sanitized public result (the
    serialization-safe shape returned by the CLI).  No templates, Excel, or
    filesystem are accessed.  ``strict`` only marks the report; it never
    changes ``result["passed"]`` or the exit code by itself.
    """

    if not isinstance(result, Mapping):
        steps: list[dict[str, Any]] = []
        _result_issue(
            steps, "result", title="填写结果", source="result",
            detail="结果不是对象。",
        )
        return _finalize(
            steps, result={}, phase="complete", strict=bool(strict),
            scope="excel",
        )

    actual_phase = phase if phase in ("plan", "complete") else _infer_phase(result)
    steps: list[dict[str, Any]] = []
    _add_plan_steps(result, steps, strict=bool(strict))
    _add_verification_steps(result, steps, phase=actual_phase)
    _add_failure_step(result, steps)

    exit_code = result.get("exitCode")
    passed = result.get("passed")
    # Contract self-check: a claimed pass must never coexist with any
    # unresolved report evidence.  The synthetic step makes that mismatch
    # fail-closed without rewriting historical fields.
    preliminary_status = _status_of(steps)
    extra_problems: list[str] = []
    if passed is False and preliminary_status == "clean":
        _result_issue(
            steps, "assessment.consistency", title="结论一致性",
            source="result.passed", status="failed",
            detail="passed=false，但所有评估步骤均为通过或已接受。",
        )
        extra_problems.append("passed=false，但输入步骤全部通过或已接受。")
        preliminary_status = _status_of(steps)
    if (
        passed is True
        and preliminary_status == "clean"
        and not (type(exit_code) is int and exit_code == 0)
    ):
        _result_issue(
            steps, "assessment.consistency", title="结论一致性",
            source="result.exitCode", status="failed",
            detail="passed=true，但 exitCode 不是 0。",
        )
        extra_problems.append("passed=true，但输入 exitCode 不是 0。")

    kind = _text(result.get("kind")) or "excel"
    return _finalize(
        steps, result=result, phase=actual_phase, strict=bool(strict),
        scope=kind, extra_problems=extra_problems,
    )


def _finalize(
    steps: list[dict[str, Any]], *, result: Mapping[str, Any],
    phase: str, strict: bool, scope: str,
    extra_problems: Sequence[str] = (),
) -> dict[str, Any]:
    status = _status_of(steps)
    passed = result.get("passed")
    exit_code = result.get("exitCode")
    failures = result.get("failures")
    effective = result.get("verificationEffective")
    verification = result.get("verification")
    raw_passed = verification.get("passed") if isinstance(verification, Mapping) else None

    problems: list[str] = list(extra_problems)
    if passed is True:
        if status != "clean":
            problems.append(f"passed=true，但 assessment.status={status}")
        if type(exit_code) is not int or exit_code != 0:
            problems.append(f"passed=true，但 exitCode={exit_code!r} 不是 0")
        if isinstance(failures, list) and failures:
            problems.append("passed=true，但 failures 非空")
        if effective is not None and (
            not isinstance(effective, Mapping) or effective.get("passed") is not True
        ):
            problems.append("passed=true，但 verificationEffective.passed 不是 true")
        elif effective is None and raw_passed is False:
            problems.append("passed=true，但审核报告 passed=false")
    elif passed is False:
        if status == "clean":
            problems.append("passed=false，但所有步骤均为通过")
        if type(exit_code) is not int or exit_code not in (1, 2):
            problems.append(f"passed=false，但 exitCode={exit_code!r} 不在 1/2")
    elif passed is None:
        problems.append("passed 缺失")
    else:
        problems.append("passed 不是布尔值")

    consistent = not problems
    finding = "；".join(problems) or None

    status_counts = Counter(str(step.get("status")) for step in steps)
    counts: dict[str, int] = {"steps": len(steps)}
    for status_name in STEP_STATUSES:
        counts[status_name] = status_counts.get(status_name, 0)
    required = [step for step in steps if step.get("required") is True]
    counts["required"] = len(required)
    counts["requiredUnresolved"] = sum(
        1 for step in required
        if step.get("accepted") is not True
        and step.get("status") in ("not_evaluated", "skipped")
    )
    counts["accepted"] = sum(1 for step in steps if step.get("accepted") is True)

    not_evaluated = [
        {
            "id": step["id"], "required": step.get("required") is True,
            "boundary": step.get("boundary") is True,
            "accepted": step.get("accepted") is True,
            "reason": step.get("detail") or "",
        }
        for step in steps
        if step.get("status") in ("not_evaluated", "skipped")
    ]
    exceptions = [
        {
            "id": step["id"], "status": step["status"],
            "severity": step.get("severity"),
            "required": step.get("required") is True,
            "accepted": step.get("accepted") is True,
            **({"acceptedBy": step["acceptedBy"]}
               if step.get("acceptedBy") else {}),
        }
        for step in steps
        if step.get("status") in ("failed", "error")
        or (
            step.get("accepted") is True
            and step.get("status") in ("not_evaluated", "skipped")
        )
    ]

    assessment: dict[str, Any] = {
        "schema": SCHEMA,
        "scope": scope,
        "phase": phase,
        "status": status,
        "tied": bool(phase == "complete" and status == "clean"
                     and consistent and passed is True and exit_code == 0),
        "strict": strict,
        "consistent": consistent,
        "consistencyFinding": finding,
        "steps": steps,
        "exceptions": exceptions,
        "notEvaluated": not_evaluated,
        "counts": counts,
    }
    return assessment


def strict_gate_failure(result: Mapping[str, Any], assessment: Mapping[str, Any]) -> bool:
    """Whether ``--require-tie`` should upgrade a passing run to a failure.

    Existing failures (exit code 1/2) are never rewritten.  A plan-phase dry
    run can still be upgraded when a required plan step is unresolved; the
    test is on the aggregate status, not on ``tied`` (which is false by design
    during a dry run).
    """

    return (
        bool(assessment.get("strict"))
        and result.get("passed") is True
        and result.get("exitCode") == 0
        and assessment.get("status") != "clean"
    )


def verdict(assessment: Mapping[str, Any]) -> int:
    """Return 0 for a clean aggregate and 1 otherwise (for callers that gate)."""

    return 0 if assessment.get("status") == "clean" else 1
