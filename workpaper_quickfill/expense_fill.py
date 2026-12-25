"""Profit and loss workpapers with plan checks and independent verification.

* The adapter uses expense-core to read journals. HD and HE use its plans.
  HC, HF, HI, HJ and HK use local layouts and verified formula totals.
* ``excel_batch.ps1 -Action fill-batch`` performs the Excel COM write and
  recalculation in one hidden Excel session;
* ``audit_verify.py`` performs the independent post-fill audit.

The Excel writer deliberately keeps old #NAME? errors in this template visible
to the verifier.  A profile may explicitly sign off specific sheet!cell +
errorValue existing ``excel_error`` records via
``verify.acceptedExistingErrors``; those records still appear in the (sanitized)
verifier report and are never silently dropped.  Unchanged template placeholders require a separate
opt-in. Formula changes remain blocking.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import tempfile
import time
from collections.abc import Callable, Mapping, Sequence
from pathlib import Path
from typing import Any

from .assessment import build_assessment, strict_gate_failure
from .excel_common import (
    _FillError, _discover_tools, _effective_verify_config, _excel_options, _fail,
    _install_checked_workbook, _parse_json_output, _same_path, _validate_verify_flags,
    _verification_command,
)
from .expense_verification import (
    _accepted_existing_errors, _cached_values, _check_saved_totals, _evaluate_verification,
    _record_verification, _sanitize_verification, _unchanged_placeholders, _verifier_exit_matches,
)
from .excel_daemon import run_excel_batch_command
from .runner import run_process


SUPPORTED_SUBJECTS = {
    "6403": "税金及附加", "6601": "销售费用", "6602": "管理费用", "6603": "财务费用",
    "6111": "投资收益", "6301": "营业外收入", "6711": "营业外支出",
}
SUBJECT_HELP = "expense 支持 " + "、".join(
    f"{name}（{code}）" for code, name in SUPPORTED_SUBJECTS.items()
) + "。"
TOC_KEYS = ("company", "periodEnd", "preparer", "reviewer", "preparedDate", "reviewedDate")
ASSISTANT_ENV_KEYS = ("WORKPAPER_FILL_ASSISTANT_HOME", "WORKPAPER_EXPENSE_HOME")
JOURNAL_SUFFIXES = {".xlsx", ".xlsm", ".xls"}


def _sanitize_text(value: Any, *, limit: int = 500) -> str:
    text = str(value).replace("\r", " ").replace("\n", " ")
    text = re.sub(r"「[^」]*」", "「…」", text)
    # Low-confidence mapping warnings put the journal item/sub-item before the
    # arrow.  That text is client-derived, so hide the whole source side.
    text = re.sub(r"(待确认归属：).*?(\s*→)", r"\1〔已隐藏〕\2", text)
    if "待确认归属：" in text and "→" not in text:
        text = re.sub(r"(待确认归属：).*$", r"\1〔已隐藏〕", text)
    text = re.sub(r"待写值\s+.*$", "待写值 …", text)
    text = re.sub(r"公式格（=[^）]*）", "公式格（=…）", text)
    if len(text) > limit:
        text = text[:limit].rstrip() + "…"
    return text


def _read_profile(path: Path) -> dict[str, Any]:
    try:
        with path.open("r", encoding="utf-8-sig") as handle:
            profile = json.load(handle)
    except Exception as exc:
        _fail("excel_expense_profile_invalid", f"无法读取 expense profile：{exc}")
    if not isinstance(profile, dict):
        _fail("excel_expense_profile_invalid", "expense profile 顶层必须是对象。")
    if profile.get("kind") not in ("expense", "subject"):
        _fail(
            "excel_expense_profile_kind_invalid",
            "此分支只接受 expense 或 subject 配置。",
        )
    source = profile.get("source") or {}
    toc = profile.get("toc") or {}
    overrides = profile.get("overrides") or {}
    verify_cfg = profile.get("verify") or {}
    if not isinstance(source, dict):
        _fail("excel_expense_profile_invalid", "profile.source 必须是对象。")
    if not isinstance(toc, dict):
        _fail("excel_expense_profile_invalid", "profile.toc 必须是对象。")
    if not isinstance(overrides, dict):
        _fail("excel_expense_profile_invalid", "profile.overrides 必须是对象。")
    if not isinstance(verify_cfg, dict):
        _fail("excel_expense_profile_invalid", "profile.verify 必须是对象。")
    _validate_verify_flags(verify_cfg)
    for key, value in toc.items():
        if key not in TOC_KEYS:
            _fail(
                "excel_expense_profile_invalid",
                f"profile.toc 含不支持的键 {key!r}；允许：{', '.join(TOC_KEYS)}。",
            )
        if value is not None and not isinstance(value, str):
            _fail("excel_expense_profile_invalid", f"profile.toc.{key} 必须是字符串。")
    for key, value in overrides.items():
        if not isinstance(key, str) or not isinstance(value, str):
            _fail("excel_expense_profile_invalid", "profile.overrides 的键和值必须是字符串。")
    return profile


def _apply_toc(
    profile_toc: dict[str, Any],
    overrides: Sequence[str] | Mapping[str, str] | None,
) -> dict[str, str]:
    toc: dict[str, str] = {}
    for key, value in profile_toc.items():
        if key not in TOC_KEYS:
            _fail("excel_expense_profile_invalid", f"profile.toc 含不支持的键 {key!r}。")
        if value is not None and not isinstance(value, str):
            _fail("excel_expense_profile_invalid", f"profile.toc.{key} 必须是字符串。")
        if value:
            toc[key] = value
    if overrides is None:
        return toc
    if isinstance(overrides, Mapping):
        items = overrides.items()
    else:
        parsed: list[tuple[str, str]] = []
        for raw in overrides:
            if not isinstance(raw, str) or "=" not in raw:
                _fail(
                    "excel_expense_argument_error",
                    "--set 必须是 key=value 形式。",
                )
            key, value = raw.split("=", 1)
            parsed.append((key.strip(), value))
        items = parsed
    for key, value in items:
        key = str(key).strip()
        if key not in TOC_KEYS:
            _fail(
                "excel_expense_argument_error",
                f"--set 不支持的键 {key!r}；允许：{', '.join(TOC_KEYS)}。",
            )
        toc[key] = str(value)
    return toc


def _resolve_node(node: str | Path | None = None) -> str | None:
    raw = str(node).strip() if node else os.environ.get("WORKPAPER_NODE", "").strip()
    candidate: str | None
    if raw:
        path = Path(raw).expanduser()
        if path.is_file():
            candidate = str(path)
        else:
            candidate = shutil.which(raw)
    else:
        candidate = shutil.which("node")
    if not candidate:
        return None
    candidate_path = Path(candidate)
    if not candidate_path.is_file():
        return None
    if candidate_path.suffix.lower() in {".cmd", ".bat"}:
        # Some Windows installs expose Node through a small .cmd shim.
        # Read the shim to find node.exe; CreateProcess cannot run the shim
        # directly, and parsing avoids a shell command-injection surface.
        try:
            text = candidate_path.read_text(encoding="utf-8", errors="ignore")
            match = re.search(r'"([^"\r\n]*node\.exe)"', text, re.IGNORECASE)
            if match:
                node_exe = Path(match.group(1)).expanduser()
                if node_exe.is_file():
                    return str(node_exe)
        except Exception:
            pass
        return None
    return str(candidate_path)


def _resolve_expense_home(explicit: str | Path | None = None) -> Path | None:
    project_root = Path(__file__).resolve().parent.parent
    candidates: list[Any] = [explicit]
    candidates.extend(os.environ.get(key) for key in ASSISTANT_ENV_KEYS)
    candidates.extend(
        [
            Path.cwd() / "底稿填充助手",
            project_root.parent / "审计程序" / "底稿填充助手",
            project_root.parent / "底稿填充助手",
        ]
    )
    for value in candidates:
        if not value:
            continue
        home = Path(value).expanduser()
        if not home.is_absolute():
            home = (Path.cwd() / home).resolve()
        if (
            (home / "expense-core.js").is_file()
            and (home / "vendor" / "xlsx.full.min.js").is_file()
        ):
            return home
    return None


def _resolve_powershell() -> str | None:
    for name in ("powershell", "pwsh"):
        found = shutil.which(name)
        if found:
            return found
    return None


def _discover_expense_tools(verifier: str | Path | None) -> tuple[Path, Path]:
    try:
        _xlsx_fast, audit_verify = _discover_tools(verifier)
    except _FillError as exc:
        _fail("excel_expense_verifier_missing", exc.message)
    batch = audit_verify.parent / "excel_batch.ps1"
    if not batch.is_file():
        _fail(
            "excel_expense_batch_missing",
            "在 workpaper-verifier 目录中找不到 excel_batch.ps1；expense 写入需要它。",
        )
    return audit_verify, batch


def _safe_plan_summary(plan: dict[str, Any]) -> dict[str, Any]:
    checks: list[dict[str, Any]] = []
    for item in plan.get("checks") or []:
        if isinstance(item, dict):
            checks.append(
                {
                    "label": _sanitize_text(item.get("label") or ""),
                    "ok": bool(item.get("ok")),
                }
            )
    warnings = [
        _sanitize_text(item)
        for item in (plan.get("warnings") or [])
        if isinstance(item, str)
    ]
    jobs = [job for job in (plan.get("jobs") or []) if isinstance(job, dict)]
    job_sheets = [str(job.get("sheet") or "") for job in jobs]
    current = plan.get("current") if isinstance(plan.get("current"), dict) else None
    prior = plan.get("prior") if isinstance(plan.get("prior"), dict) else None

    def _current_summary(item: Any) -> dict[str, Any] | None:
        if not isinstance(item, dict):
            return None
        return {
            "records": item.get("records"),
            "closingSkipped": item.get("closingSkipped"),
            "periodChecked": item.get("periodChecked"),
        }

    summary = {
        "subjectCode": plan.get("subjectCode"),
        "subjectName": plan.get("subjectName"),
        "auditSheet": plan.get("auditSheet"),
        "monthlySheet": plan.get("monthlySheet"),
        "jobSheets": job_sheets,
        "previewCount": plan.get("previewCount"),
        "cellCount": plan.get("cellCount"),
        "uncertainMappings": plan.get("uncertainMappings"),
        "current": _current_summary(current),
        "prior": _current_summary(prior),
        "checks": checks,
        "warnings": warnings,
    }
    if plan.get("skippedZeroAmounts"):
        summary["skippedZeroAmounts"] = plan["skippedZeroAmounts"]
    coverage = _safe_coverage(plan.get("coverage"))
    if coverage is not None:
        summary["coverage"] = coverage
    confirmation = plan.get("confirmation")
    if isinstance(confirmation, dict):
        summary["confirmation"] = {
            key: _sanitize_text(value) if isinstance(value, str) else value
            for key, value in confirmation.items()
            if key
            in {
                "version",
                "mode",
                "year",
                "periodEnd",
                "currency",
                "unit",
                "balanceLayout",
                "blankZero",
            }
        }
    return summary


def _safe_coverage(raw: Any) -> dict[str, Any] | None:
    if not isinstance(raw, dict):
        return None
    checks: list[dict[str, Any]] = []
    for item in raw.get("checks") or []:
        if not isinstance(item, dict):
            continue
        status = item.get("status")
        if status not in ("passed", "failed", "not_evaluated", "skipped"):
            status = "unknown"
        check: dict[str, Any] = {
            "key": _sanitize_text(item.get("key") or ""),
            "status": status,
        }
        if item.get("note"):
            check["note"] = _sanitize_text(item.get("note"))
        if isinstance(item.get("rowsChecked"), int):
            check["rowsChecked"] = item["rowsChecked"]
        if item.get("accepted") is True:
            check["accepted"] = True
            if isinstance(item.get("acceptedBy"), str) and item["acceptedBy"].strip():
                check["acceptedBy"] = _sanitize_text(item["acceptedBy"])
        checks.append(check)
    tables = raw.get("tables")
    return {
        "scope": _sanitize_text(raw.get("scope") or ""),
        "mode": _sanitize_text(raw.get("mode") or ""),
        "selectedRows": raw.get("selectedRows") if isinstance(raw.get("selectedRows"), int) else None,
        "tables": [_sanitize_text(t) for t in tables if isinstance(t, str)]
        if isinstance(tables, list) else [],
        "checks": checks,
    }


def _jobs_need_row_edits(jobs: Sequence[Any]) -> bool:
    """Return True if any plan job asks Excel to insert or delete rows."""

    candidates: list[Mapping[str, Any]] = []
    for job in jobs:
        if not isinstance(job, Mapping):
            continue
        candidates.append(job)
        nested = job.get("sheets")
        if isinstance(nested, list):
            candidates.extend(item for item in nested if isinstance(item, Mapping))
    for job in candidates:
        try:
            if int(job.get("insertCount") or 0) != 0:
                return True
        except (TypeError, ValueError):
            return True
        if job.get("insertRow") or job.get("deleteRows"):
            return True
    return False


def _validate_plan(plan_obj, result, registered, allow_expense_warnings):
    warnings = result["warnings"]
    jobs = plan_obj.get("jobs")
    zero_only = (
        registered and jobs == [] and plan_obj.get("cellCount") == 0
        and plan_obj.get("skippedZeroAmounts", 0) > 0
    )
    if not isinstance(jobs, list) or (not jobs and not zero_only):
        _fail(
            "excel_expense_plan_empty",
            "expense 适配器没有返回写入任务。")
    subject_code = str(plan_obj.get("subjectCode") or "")
    if not registered and subject_code not in SUPPORTED_SUBJECTS:
        _fail(
            "excel_expense_subject_unsupported",
            SUBJECT_HELP)
    totals = plan_obj.get("totals") or []
    if not registered and subject_code not in ("6601", "6602") and not totals:
        _fail("excel_expense_totals_missing", "未生成重算核对计划。")
    if totals:
        result["plan"]["totalChecks"] = len(totals)
    if _jobs_need_row_edits(jobs):
        _fail(
            "excel_expense_row_edits_unsupported",
            "expense 计划包含插入或删除行字段；当前版本不支持行编辑，已拒绝执行。"
            "请改用在模板中预留占位项目行的做法，或先人工调整模板。")
    summary = result["plan"] or {}
    failed_checks = [
        item for item in summary.get("checks", []) if not item.get("ok")
    ]
    uncertain = int(plan_obj.get("uncertainMappings") or 0)
    if (failed_checks or uncertain) and not allow_expense_warnings:
        _fail(
            "excel_expense_unconfirmed_plan",
            f"expense 计划存在待确认项（低置信度归属 {uncertain} 个、自检未通过 {len(failed_checks)} 项）；"
            "请修正 profile.overrides/数据，或显式传 --allow-expense-warnings。")
    if allow_expense_warnings and failed_checks:
        warnings.append(
            {
                "type": "excel_expense_checks_not_all_passed",
                "message": f"{len(failed_checks)} 项 expense 计划自检未通过，已按 --allow-expense-warnings 继续。",
            }
        )
    if uncertain and allow_expense_warnings:
        warnings.append(
            {
                "type": "excel_expense_uncertain_mappings",
                "message": f"{uncertain} 个归属为低置信度，已按 --allow-expense-warnings 继续。",
            }
        )
    planned_cells = int(plan_obj.get("cellCount") or 0)
    result["fill"]["plannedCells"] = planned_cells
    if planned_cells <= 0 and not zero_only:
        _fail("excel_expense_plan_empty", "expense 计划没有待写入格。")
    return subject_code


def _init_expense_result(
    template_path: str | Path | None,
    data_path: str | Path | None,
    out_path: str | Path | None,
    profile_path: str | Path | None,
) -> dict[str, Any]:
    return {
        "command": "fill",
        "kind": "expense",
        "passed": False,
        "exitCode": 1,
        "template": str(template_path) if template_path is not None else None,
        "data": str(data_path) if data_path is not None else None,
        "priorData": None,
        "out": str(out_path) if out_path is not None else None,
        "profile": str(profile_path) if profile_path is not None else None,
        "fill": {
            "attempted": False,
            "engine": "excel_batch",
            "succeeded": False,
            "plannedCells": None,
            "writtenCells": None,
        },
        "plan": None,
        "verification": None,
        "verificationEffective": None,
        "failures": [],
        "warnings": [],
    }


def _finish_expense_result(
    result: dict[str, Any],
    require_tie: bool,
    started: float,
    passed: bool,
    exit_code: int,
) -> dict[str, Any]:
    failures = result["failures"]
    result["passed"] = bool(passed)
    result["exitCode"] = int(exit_code)
    assessment = build_assessment(result, strict=bool(require_tie))
    if strict_gate_failure(result, assessment):
        failure_type = (
            "subject_not_tied"
            if result.get("kind") == "subject"
            else "excel_not_tied"
        )
        failures.append(
            {
                "type": failure_type,
                "message": (
                    "严格门禁未通过：assessment.status="
                    f"{assessment['status']}，存在未通过、错误或未接受的评估项；"
                    "请核对 assessment.steps 与 notEvaluated。"
                ),
            }
        )
        result["passed"] = False
        result["exitCode"] = 1
        assessment = build_assessment(result, strict=True)
    result["assessment"] = assessment
    result["elapsedMs"] = int((time.perf_counter() - started) * 1000)
    return result


def _strict_preflight_result(
    result: dict[str, Any],
    require_tie: bool,
    started: float,
    phase: str,
) -> dict[str, Any] | None:
    """Block a strict run before it can produce a deliverable.

    The final ``finish`` gate still reports unresolved assessment state, but a
    strict failure must never leave a newly written workbook at ``--out``.
    Probe with a would-be passing result so only the assessment rules decide,
    not the not-yet-updated initial fields.
    """

    if not require_tie:
        return None
    probe = dict(result)
    probe["passed"] = True
    probe["exitCode"] = 0
    probe["failures"] = []
    assessment = build_assessment(probe, phase=phase, strict=True)
    if not strict_gate_failure(probe, assessment):
        return None
    failure_type = (
        "subject_not_tied"
        if result.get("kind") == "subject"
        else "excel_not_tied"
    )
    result["failures"].append(
        {
            "type": failure_type,
            "message": (
                f"严格门禁未通过（{phase} 阶段）：assessment.status="
                f"{assessment['status']}；结果不会写到 --out。"
            ),
        }
    )
    return _finish_expense_result(result, require_tie, started, False, 1)


def _prepare_expense_job(
    result: dict[str, Any],
    *,
    template_path: Path,
    data_path: Path,
    out_path: Path,
    profile_path: Path | None,
    temp_root: Path,
    started: float,
    run_process_fn: Callable[[Sequence[str]], Any] | None = None,
    resolve_powershell_fn: Callable[[], str | None] | None = None,
    ledgers=None,
    prior_data: str | Path | None = None,
    toc_overrides: Sequence[str] | Mapping[str, str] | None = None,
    dry_run: bool = False,
    overwrite: bool = False,
    verify: bool = True,
    stale_years: Sequence[int] | Sequence[str] = (),
    cutoff: str | None = None,
    tieout: str | None = None,
    cache_dir: str | None = None,
    allow_placeholders: bool = False,
    recalc: bool = False,
    verifier: str | Path | None = None,
    expense_home: str | Path | None = None,
    node: str | Path | None = None,
    allow_expense_warnings: bool = False,
    require_tie: bool = False,
    defer_adapter: bool = False,
    check_hygiene: bool = False,
    sarif: str | None = None,
) -> dict[str, Any]:
    """Validate and plan one expense/subject job without touching ``--out``."""

    failures = result["failures"]
    warnings = result["warnings"]
    process_runner = run_process_fn or run_process
    powershell_resolver = resolve_powershell_fn or _resolve_powershell

    def add_failure(failure_type: str, message: str) -> None:
        failures.append({"type": failure_type, "message": message})

    def done(passed: bool = False, exit_code: int = 2) -> dict[str, Any]:
        _finish_expense_result(result, require_tie, started, passed, exit_code)
        return {
            "result": result,
            "finished": True,
            "require_tie": require_tie,
            "temp_root": temp_root,
            "temp_out": temp_root / "filled.xlsx",
            "baseline_path": temp_root / "baseline.xlsx",
        }

    try:
        if not template_path.is_file():
            _fail("excel_expense_template_missing", "底稿模板不存在。")
        if template_path.suffix.lower() != ".xlsx":
            _fail(
                "excel_expense_template_unsupported",
                "此配方只支持 .xlsx 底稿模板。",
            )
        if data_path.suffix.lower() not in JOURNAL_SUFFIXES:
            _fail(
                "excel_expense_data_unsupported",
                "本期序时账必须是 .xlsx / .xlsm / .xls。",
            )
        if not data_path.is_file():
            _fail("excel_expense_data_missing", "本期来源文件不存在。")
        if out_path.suffix.lower() != ".xlsx":
            _fail("excel_expense_output_unsupported", "--out 必须以 .xlsx 结尾。")
        if out_path.exists() and out_path.is_dir():
            _fail("excel_expense_output_is_dir", "--out 指向的是目录，请提供工作簿文件路径。")
        if profile_path is None:
            _fail("excel_expense_profile_required", "expense 填写必须提供 --profile。")
        if not profile_path.is_file():
            _fail("excel_expense_profile_missing", "expense profile 不存在。")
        profile_data = _read_profile(profile_path)
        registered = profile_data.get("kind") == "subject"
        if registered:
            result["kind"] = "subject"
            if (
                not verify
                or prior_data
                or allow_placeholders
                or (profile_data.get("verify") or {}).get("allowPlaceholders")
            ):
                _fail("subject_invalid", "subject 需开启独立审核和占位符检查，且不接受 --prior-data。")
        source = profile_data.get("source") or {}
        toc = _apply_toc(profile_data.get("toc") or {}, toc_overrides)
        accepted_existing_errors = _accepted_existing_errors(profile_data)
        verify_cfg = profile_data.get("verify") or {}
        if "requireTie" in verify_cfg:
            raw_require_tie = verify_cfg.get("requireTie")
            if not isinstance(raw_require_tie, bool):
                _fail(
                    "excel_expense_profile_invalid",
                    "verify.requireTie 必须是布尔值。",
                )
            require_tie = bool(require_tie or raw_require_tie)
        compare_placeholders = verify_cfg.get("allowExistingPlaceholders", False)
        if not isinstance(compare_placeholders, bool) or (
            compare_placeholders
            and (allow_placeholders or verify_cfg.get("allowPlaceholders"))
        ):
            _fail(
                "excel_expense_profile_invalid",
                "verify.allowExistingPlaceholders 必须是布尔值，且不能与跳过占位符检查同时启用。",
            )

        expected_subject = profile_data.get("subject") or source.get("subject")
        if expected_subject is not None:
            expected_subject = str(expected_subject)
            if not registered and expected_subject not in SUPPORTED_SUBJECTS:
                _fail(
                    "excel_expense_subject_unsupported",
                    SUBJECT_HELP,
                )

        prior_path: Path | None = None
        if prior_data:
            prior_path = Path(prior_data).expanduser().resolve()
        elif source.get("prior"):
            prior_candidate = Path(str(source.get("prior"))).expanduser()
            if not prior_candidate.is_absolute():
                prior_candidate = (profile_path.parent / prior_candidate).resolve()
            prior_path = prior_candidate.resolve()
        if prior_path is not None:
            result["priorData"] = str(prior_path)
            if prior_path.suffix.lower() not in JOURNAL_SUFFIXES:
                _fail(
                    "excel_expense_prior_unsupported",
                    "上期序时账必须是 .xlsx / .xlsm / .xls。",
                )
            if _same_path(prior_path, data_path):
                _fail("excel_expense_same_period_data", "本期和上期序时账不能使用同一文件。")
            if not prior_path.is_file():
                _fail("excel_expense_prior_missing", "上期序时账不存在。")

        if _same_path(out_path, template_path):
            _fail("excel_expense_output_same_as_input", "输出路径不得与模板相同。")
        if _same_path(out_path, data_path):
            _fail("excel_expense_output_same_as_input", "输出路径不得与本期序时账相同。")
        if prior_path is not None and _same_path(out_path, prior_path):
            _fail("excel_expense_output_same_as_input", "输出路径不得与上期序时账相同。")
        if _same_path(out_path, profile_path):
            _fail("excel_expense_output_same_as_input", "输出路径不得与 profile 相同。")
        if out_path.exists() and not overwrite and not dry_run:
            _fail(
                "excel_expense_output_exists",
                "输出文件已存在；传 --overwrite 允许覆盖。",
            )
        if not registered and not toc.get("company"):
            warnings.append(
                {
                    "type": "excel_expense_toc_company_missing",
                    "message": "未提供被审计单位（profile.toc.company 或 --set company=...）。",
                }
            )
        if not registered and not toc.get("periodEnd"):
            warnings.append(
                {
                    "type": "excel_expense_toc_period_missing",
                    "message": "未提供报表截止日/期间（profile.toc.periodEnd 或 --set periodEnd=...）。",
                }
            )

        node_path: str | None = None
        expense_home_path: Path | None = None
        adapter_path: Path | None = None
        if not registered:
            node_path = _resolve_node(node)
            if node_path is None:
                _fail(
                    "excel_expense_node_missing",
                    "找不到 Node.js（expense 适配器需要 Node）；请安装 Node 或把 WORKPAPER_NODE 设为 node.exe。",
                )
            expense_home_path = _resolve_expense_home(expense_home)
            if expense_home_path is None:
                _fail(
                    "excel_expense_home_missing",
                    "找不到底稿填充助手目录（需含 expense-core.js 与 vendor/xlsx.full.min.js）。"
                    "请传 --expense-home 或设置 WORKPAPER_FILL_ASSISTANT_HOME。",
                )
            adapter_path = Path(__file__).resolve().parent / "js" / "expense_adapter.cjs"
            if not adapter_path.is_file():
                _fail("excel_expense_adapter_missing", "找不到 expense 适配器脚本。")

        powershell: str | None = None
        audit_path: Path | None = None
        batch_path: Path | None = None
        effective_verify: dict[str, Any] | None = None
        if not dry_run:
            if os.name != "nt":
                _fail(
                    "excel_expense_requires_windows",
                    "expense 写入依赖 Excel COM，只能在 Windows 上执行；可以先用 --dry-run 检查计划。",
                )
            powershell = powershell_resolver()
            if powershell is None:
                _fail(
                    "excel_expense_powershell_missing",
                    "找不到 PowerShell；expense 写入需要它调用 excel_batch.ps1。",
                )
            audit_path, batch_path = _discover_expense_tools(verifier)
            if verify:
                effective_verify = _effective_verify_config(
                    profile=profile_data,
                    profile_dir=profile_path.parent,
                    stale_years=stale_years,
                    cutoff=cutoff,
                    tieout=tieout,
                    cache_dir=cache_dir,
                    allow_placeholders=allow_placeholders,
                    recalc=recalc,
                    check_hygiene=check_hygiene,
                    sarif=sarif,
                )

        registered_snapshot: Path | None = None
        if registered:
            from .subjects import build_plan

            plan_template = template_path
            if not dry_run:
                # Copy before planning: the verified fingerprint, the plan
                # and the Excel write then all refer to this one version.
                registered_snapshot = temp_root / "registered.xlsx"
                shutil.copyfile(template_path, registered_snapshot)
                plan_template = registered_snapshot
            plan_obj = build_plan(plan_template, data_path, profile_data, toc, ledgers=ledgers)
            result["plan"] = _safe_plan_summary(plan_obj)
        else:
            request_path = temp_root / "adapter-request.json"
            plan_path = temp_root / "adapter-plan.json"
            request = {
                "templatePath": str(template_path),
                "currentPath": str(data_path),
                "priorPath": str(prior_path) if prior_path else None,
                "expectedSubject": expected_subject,
                "toc": toc,
                "overrides": profile_data.get("overrides") or {},
                "expenseCorePath": str(expense_home_path / "expense-core.js"),
                "xlsxPath": str(expense_home_path / "vendor" / "xlsx.full.min.js"),
            }
            if defer_adapter:
                return {
                    "result": result,
                    "finished": False,
                    "deferred_adapter": True,
                    "adapter_request": request,
                    "node_path": node_path,
                    "adapter_path": adapter_path,
                    "template_path": template_path,
                    "data_path": data_path,
                    "out_path": out_path,
                    "profile_path": profile_path,
                    "registered": registered,
                    "profile_data": profile_data,
                    "accepted_existing_errors": accepted_existing_errors,
                    "compare_placeholders": compare_placeholders,
                    "effective_verify": effective_verify,
                    "audit_path": audit_path,
                    "batch_path": batch_path,
                    "powershell": powershell,
                    "verify": verify,
                    "dry_run": dry_run,
                    "require_tie": require_tie,
                    "started": started,
                    "overwrite": overwrite,
                    "allow_expense_warnings": allow_expense_warnings,
                    "temp_root": temp_root,
                    "temp_out": temp_root / "filled.xlsx",
                    "baseline_path": temp_root / "baseline.xlsx",
                }
            request_path.write_text(
                json.dumps(request, ensure_ascii=False), encoding="utf-8"
            )
            adapter_cmd = [
                node_path,
                str(adapter_path),
                "--request",
                str(request_path),
                "--plan",
                str(plan_path),
            ]
            result["fill"]["adapterCommand"] = adapter_cmd
            try:
                adapter_proc = process_runner(adapter_cmd)
            except Exception as exc:
                add_failure(
                    "excel_expense_adapter_exception",
                    f"调用 expense 适配器失败：{exc}",
                )
                return done(False, 1)
            plan_obj = (
                _parse_json_output(plan_path.read_text(encoding="utf-8"))
                if plan_path.is_file()
                else None
            )
            if not isinstance(plan_obj, dict):
                detail = _sanitize_text(adapter_proc.stderr[-1000:]) if adapter_proc.stderr else ""
                message = "expense 适配器未返回可解析的 plan JSON"
                if detail:
                    message += f"：{detail}"
                add_failure("excel_expense_adapter_failed", message)
                return done(False, 2)
            result["plan"] = _safe_plan_summary(plan_obj)
            if adapter_proc.returncode != 0 or plan_obj.get("ok") is not True:
                message = _sanitize_text(
                    plan_obj.get("error") or "expense 适配器报告失败。"
                )
                add_failure("excel_expense_plan_failed", message)
                return done(False, 2)
        subject_code = _validate_plan(
            plan_obj, result, registered, allow_expense_warnings
        )
        if dry_run:
            result["dryRun"] = True
            _finish_expense_result(result, require_tie, started, True, 0)
            return {
                "result": result,
                "finished": True,
                "dry_run": True,
                "require_tie": require_tie,
                "temp_root": temp_root,
                "temp_out": temp_root / "filled.xlsx",
                "baseline_path": temp_root / "baseline.xlsx",
            }

        strict_plan_block = _strict_preflight_result(result, require_tie, started, "plan")
        if strict_plan_block is not None:
            return {
                "result": strict_plan_block,
                "finished": True,
                "require_tie": require_tie,
                "temp_root": temp_root,
                "temp_out": temp_root / "filled.xlsx",
                "baseline_path": temp_root / "baseline.xlsx",
            }

        if registered:
            # Excel writes the snapshot that build_plan already fingerprinted.
            assert registered_snapshot is not None
            template_path = registered_snapshot
        return {
            "result": result,
            "finished": False,
            "plan_obj": plan_obj,
            "template_path": template_path,
            "data_path": data_path,
            "out_path": out_path,
            "profile_path": profile_path,
            "registered": registered,
            "profile_data": profile_data,
            "accepted_existing_errors": accepted_existing_errors,
            "compare_placeholders": compare_placeholders,
            "effective_verify": effective_verify,
            "audit_path": audit_path,
            "batch_path": batch_path,
            "powershell": powershell,
            "subject_code": subject_code,
            "verify": verify,
            "require_tie": require_tie,
            "started": started,
            "overwrite": overwrite,
            "temp_root": temp_root,
            "temp_out": temp_root / "filled.xlsx",
            "baseline_path": temp_root / "baseline.xlsx",
        }
    except _FillError as exc:
        add_failure(exc.failure_type, exc.message)
        return done(False, exc.exit_code)
    except Exception as exc:
        add_failure(
            "excel_expense_unexpected_error",
            f"{type(exc).__name__}: {_sanitize_text(exc)}",
        )
        return done(False, 2)


def _finalize_prepared_expense_plan(
    prepared: dict[str, Any],
    plan_obj: Any,
    adapter_exit_code: int,
    *,
    stderr: str = "",
) -> dict[str, Any]:
    """Complete Stage-1 validation for a deferred batch expense adapter job."""

    result = prepared["result"]
    failures = result["failures"]
    require_tie = prepared["require_tie"]
    started = prepared["started"]
    temp_root = prepared["temp_root"]

    def done(passed: bool = False, exit_code: int = 2) -> dict[str, Any]:
        _finish_expense_result(result, require_tie, started, passed, exit_code)
        return {
            "result": result,
            "finished": True,
            "require_tie": require_tie,
            "temp_root": temp_root,
            "temp_out": prepared["temp_out"],
            "baseline_path": prepared["baseline_path"],
        }

    try:
        if not isinstance(plan_obj, dict):
            detail = _sanitize_text(stderr[-1000:]) if stderr else ""
            message = "expense 适配器未返回可解析的 plan JSON"
            if detail:
                message += f"：{detail}"
            failures.append({"type": "excel_expense_adapter_failed", "message": message})
            return done(False, 2)
        result["plan"] = _safe_plan_summary(plan_obj)
        if adapter_exit_code != 0 or plan_obj.get("ok") is not True:
            message = _sanitize_text(plan_obj.get("error") or "expense 适配器报告失败。")
            failures.append({"type": "excel_expense_plan_failed", "message": message})
            return done(False, 2)
        subject_code = _validate_plan(
            plan_obj, result, prepared["registered"], prepared["allow_expense_warnings"]
        )
        if prepared.get("dry_run"):
            result["dryRun"] = True
            _finish_expense_result(result, require_tie, started, True, 0)
            return {
                "result": result,
                "finished": True,
                "dry_run": True,
                "require_tie": require_tie,
                "temp_root": temp_root,
                "temp_out": prepared["temp_out"],
                "baseline_path": prepared["baseline_path"],
            }
        strict_plan_block = _strict_preflight_result(result, require_tie, started, "plan")
        if strict_plan_block is not None:
            return {
                "result": strict_plan_block,
                "finished": True,
                "require_tie": require_tie,
                "temp_root": temp_root,
                "temp_out": prepared["temp_out"],
                "baseline_path": prepared["baseline_path"],
            }
        return {
            **{k: v for k, v in prepared.items() if k not in ("deferred_adapter", "adapter_request", "node_path", "adapter_path", "dry_run", "allow_expense_warnings")},
            "plan_obj": plan_obj,
            "subject_code": subject_code,
        }
    except _FillError as exc:
        failures.append({"type": exc.failure_type, "message": exc.message})
        return done(False, exc.exit_code)
    except Exception as exc:
        failures.append(
            {
                "type": "excel_expense_unexpected_error",
                "message": f"{type(exc).__name__}: {_sanitize_text(exc)}",
            }
        )
        return done(False, 2)


def _validate_excel_write_item(
    item: Any,
    baseline_item: Any,
    baseline_path: Path,
    temp_out: Path,
    plan_obj: dict[str, Any],
    result: dict[str, Any],
    accepted_existing_errors: Sequence[Mapping[str, Any]],
    engine_exit_code: Any,
) -> tuple[dict[str, str], dict[tuple[str, int, int], Any], Any]:
    """Validate one write task and its optional pristine-template baseline."""

    if not isinstance(item, dict):
        _fail("excel_expense_engine_failed", "excel_batch 任务记录不完整。", exit_code=1)
    jobs = plan_obj["jobs"]
    totals = plan_obj.get("totals") or []
    planned_cells = result["fill"]["plannedCells"]
    baseline_errors: dict[str, str] = {}
    if baseline_item is not None:
        if (
            not isinstance(baseline_item, dict)
            or baseline_item.get("writtenCells") != 0
            or not baseline_path.is_file()
            or not isinstance(baseline_item.get("errorCount"), int)
        ):
            _fail("excel_expense_baseline_failed", "无法核实未填写模板的重算结果。", exit_code=1)
        baseline_errors = _cached_values(
            baseline_path,
            {entry["location"] for entry in accepted_existing_errors},
            "e",
        )
        result["fill"]["baselineErrorCount"] = baseline_item.get("errorCount")

    result["fill"]["engineExitCode"] = engine_exit_code
    result["fill"]["engineReportedErrorCount"] = item.get("errorCount")
    result["fill"]["engineFormulaCount"] = item.get("formulaCount")
    result["fill"]["engineElapsedMs"] = item.get("elapsedMs")
    if item.get("error"):
        result["fill"]["engineError"] = _sanitize_text(item.get("error"))
    written = item.get("writtenCells")
    result["fill"]["writtenCells"] = written
    if type(written) is not int:
        _fail(
            "excel_expense_engine_failed",
            "excel_batch 未能完成写入（没有 writtenCells）；详见 fill.engineError。",
            exit_code=1,
        )
    if not temp_out.is_file():
        _fail("excel_expense_engine_no_output", "excel_batch 未生成输出文件。", exit_code=1)
    if written != planned_cells:
        _fail(
            "excel_expense_engine_count_mismatch",
            f"excel_batch 报告写入 {written} 格，计划写入 {planned_cells} 格；已拒绝交付。",
            exit_code=1,
        )

    expected = {
        (job["sheet"], row["row"] + 1, cell["col"] + 1): cell["value"]
        for job in jobs for row in job["plan"] for cell in row["cells"]
    }
    if len(expected) != planned_cells:
        _fail("excel_expense_duplicate_target", "计划存在重复目标格或格数不一致。", exit_code=1)

    if totals:
        result["fill"]["verifiedTotals"] = _check_saved_totals(temp_out, totals)
    return baseline_errors, expected, item.get("errorCount")


def _skipped_zero_targets(plan_obj: Mapping[str, Any] | None) -> list[tuple[str, int, int]]:
    raw = (plan_obj or {}).get("skippedZeroTargets")
    if not isinstance(raw, list):
        return []
    targets: list[tuple[str, int, int]] = []
    for item in raw:
        if (
            isinstance(item, (list, tuple))
            and len(item) == 3
            and isinstance(item[0], str)
            and type(item[1]) is int
            and type(item[2]) is int
        ):
            targets.append((item[0], item[1], item[2]))
    return targets


def _finalize_no_verify_job(prepared: dict[str, Any]) -> dict[str, Any]:
    result = prepared["result"]
    require_tie = prepared["require_tie"]
    started = prepared["started"]
    engine_errors = prepared.get("engine_errors")
    if isinstance(engine_errors, int) and engine_errors > 0:
        result["failures"].append(
            {
                "type": "excel_expense_engine_errors_present",
                "message": (
                    f"excel_batch 写入/重算后发现 {engine_errors} 个公式错误格，且未启用独立审核；"
                    "为避免把已知错误当作成功，本结果判为失败。"
                ),
            }
        )
        return _finish_expense_result(result, require_tie, started, False, 1)
    strict_final_block = _strict_preflight_result(
        result, require_tie, started, "complete"
    )
    if strict_final_block is not None:
        return strict_final_block
    _install_checked_workbook(
        prepared["temp_out"],
        prepared["out_path"],
        prepared["overwrite"],
        prepared["expected"],
        result,
        expected_blank=_skipped_zero_targets(prepared.get("plan_obj")),
    )
    return _finish_expense_result(result, require_tie, started, True, 0)


def _finalize_verified_job(
    prepared: dict[str, Any],
    *,
    verification: Any,
    verify_exit_code: int,
) -> dict[str, Any]:
    result = prepared["result"]
    require_tie = prepared["require_tie"]
    started = prepared["started"]
    if not isinstance(verification, dict):
        result["failures"].append(
            {
                "type": "excel_expense_verify_output_invalid",
                "message": "填后审核未返回 JSON 对象。",
            }
        )
        result["verification"] = {
            "passed": False,
            "parseError": True,
            "exitCode": verify_exit_code,
            "redacted": True,
        }
        return _finish_expense_result(result, require_tie, started, False, 1)
    if not _record_verification(
        result,
        verification,
        verify_exit_code,
        prepared["effective_verify"],
        prepared["accepted_existing_errors"],
        prepared["baseline_errors"],
        prepared["compare_placeholders"],
        prepared["template_path"],
        prepared["temp_out"],
        prepared["subject_code"],
    ):
        return _finish_expense_result(result, require_tie, started, False, 1)
    strict_final_block = _strict_preflight_result(
        result, require_tie, started, "complete"
    )
    if strict_final_block is not None:
        return strict_final_block
    _install_checked_workbook(
        prepared["temp_out"],
        prepared["out_path"],
        prepared["overwrite"],
        prepared["expected"],
        result,
        expected_blank=_skipped_zero_targets(prepared.get("plan_obj")),
    )
    return _finish_expense_result(result, require_tie, started, True, 0)


def _run_batch(
    temp_root,
    template_path,
    plan_obj,
    result,
    accepted_existing_errors,
    batch_path,
    powershell,
    *,
    run_process_fn: Callable[[Sequence[str]], Any] | None = None,
    excel_daemon: bool = False,
):
    """Recalculate the temporary copy, validate counts and check formula totals."""
    runner = run_process_fn or run_process
    jobs = plan_obj["jobs"]
    totals = plan_obj.get("totals") or []
    temp_out = temp_root / "filled.xlsx"
    manifest_path = temp_root / "excel-batch-manifest.json"
    job_entry: dict[str, Any] = {
        "templatePath": str(template_path),
        "outputPath": str(temp_out),
        "sheets": jobs,
        # Full calculation prevents stale external-function caches (HD cutoff A16).
        "recalculate": "full",
    }
    for key in ("show", "hide"):
        if isinstance(plan_obj.get(key), list) and plan_obj[key]:
            job_entry[key] = plan_obj[key]
    batch_jobs = [job_entry]
    baseline_path = temp_root / "baseline.xlsx"
    if accepted_existing_errors:
        # Recalculate a pristine copy first, even for templates without cached values.
        batch_jobs.insert(0, {
            "templatePath": str(template_path), "outputPath": str(baseline_path),
            "sheets": [], "recalculate": "full",
        })
    manifest_path.write_text(
        json.dumps({"jobs": batch_jobs}, ensure_ascii=False),
        encoding="utf-8",
    )
    engine_cmd = [
        powershell,
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(batch_path),
        "-Action",
        "fill-batch",
        "-ManifestPath",
        str(manifest_path),
    ]
    result["fill"]["command"] = engine_cmd
    result["fill"]["attempted"] = True
    try:
        engine_cmd, engine_proc, engine_meta = run_excel_batch_command(
            manifest_path=manifest_path,
            batch_path=batch_path,
            powershell=powershell,
            excel_daemon=excel_daemon,
            run_process_fn=runner,
            warnings=result["warnings"],
        )
    except Exception as exc:
        _fail("excel_expense_engine_exception", f"调用 excel_batch 失败：{exc}", exit_code=1)
    result["fill"]["command"] = engine_cmd
    if engine_meta.get("engineMode") == "daemon":
        result["fill"]["engineMode"] = "daemon"
        if engine_meta.get("daemonPid") is not None:
            result["fill"]["daemonPid"] = engine_meta["daemonPid"]
    engine_report = _parse_json_output(engine_proc.stdout)
    if engine_report is None:
        detail = _sanitize_text(engine_proc.stderr[-1000:]) if engine_proc.stderr else ""
        message = f"excel_batch 未返回可解析 JSON（退出码 {engine_proc.returncode}）"
        if detail:
            message += f"：{detail}"
        _fail("excel_expense_engine_failed", message, exit_code=1)
    results_list = engine_report.get("results")
    if (not isinstance(results_list, list) or len(results_list) != len(batch_jobs)
            or not all(isinstance(record, dict) for record in results_list)):
        _fail("excel_expense_engine_failed", "excel_batch 任务记录不完整。", exit_code=1)
    baseline_item = results_list[0] if len(batch_jobs) == 2 else None
    item = results_list[-1]
    baseline_errors, expected, engine_errors = _validate_excel_write_item(
        item,
        baseline_item,
        baseline_path,
        temp_out,
        plan_obj,
        result,
        accepted_existing_errors,
        engine_proc.returncode,
    )
    return temp_out, baseline_errors, expected, engine_errors


def fill_expense(
    *,
    template: str | Path,
    data: str | Path,
    out: str | Path,
    profile: str | Path,
    prior_data: str | Path | None = None,
    toc_overrides: Sequence[str] | Mapping[str, str] | None = None,
    dry_run: bool = False,
    overwrite: bool = False,
    verify: bool = True,
    stale_years: Sequence[int] | Sequence[str] = (),
    cutoff: str | None = None,
    tieout: str | None = None,
    cache_dir: str | None = None,
    allow_placeholders: bool = False,
    recalc: bool = False,
    verifier: str | Path | None = None,
    expense_home: str | Path | None = None,
    node: str | Path | None = None,
    allow_expense_warnings: bool = False,
    require_tie: bool = False,
    excel_daemon: bool = False,
    check_hygiene: bool = False,
    sarif: str | None = None,
) -> dict[str, Any]:
    """Build a registered or expense plan, then run the shared Excel audit pipeline."""

    started = time.perf_counter()
    template_path = Path(template).expanduser().resolve()
    data_path = Path(data).expanduser().resolve()
    out_path = Path(out).expanduser().resolve()
    profile_path = (
        Path(profile).expanduser().resolve() if profile is not None else None
    )
    result = _init_expense_result(template_path, data_path, out_path, profile_path)
    with tempfile.TemporaryDirectory(prefix="quickfill-expense-") as tmp:
        prepared = _prepare_expense_job(
            result,
            template_path=template_path,
            data_path=data_path,
            out_path=out_path,
            profile_path=profile_path,
            temp_root=Path(tmp),
            started=started,
            prior_data=prior_data,
            toc_overrides=toc_overrides,
            dry_run=dry_run,
            overwrite=overwrite,
            verify=verify,
            stale_years=stale_years,
            cutoff=cutoff,
            tieout=tieout,
            cache_dir=cache_dir,
            allow_placeholders=allow_placeholders,
            recalc=recalc,
            verifier=verifier,
            expense_home=expense_home,
            node=node,
            allow_expense_warnings=allow_expense_warnings,
            require_tie=require_tie,
            check_hygiene=check_hygiene,
            sarif=sarif,
        )
        result = prepared["result"]
        if prepared.get("finished"):
            return result
        require_tie = prepared["require_tie"]
        try:
            temp_root = prepared["temp_root"]
            plan_obj = prepared["plan_obj"]
            accepted_existing_errors = prepared["accepted_existing_errors"]
            temp_out, baseline_errors, expected, engine_errors = _run_batch(
                temp_root,
                prepared["template_path"],
                plan_obj,
                result,
                accepted_existing_errors if verify else [],
                prepared["batch_path"],
                prepared["powershell"],
                excel_daemon=excel_daemon,
            )
            prepared.update(
                temp_out=temp_out,
                baseline_errors=baseline_errors,
                expected=expected,
                engine_errors=engine_errors,
            )
            if not verify:
                return _finalize_no_verify_job(prepared)

            effective_verify = prepared["effective_verify"]
            audit_path = prepared["audit_path"]
            warnings = result["warnings"]
            assert effective_verify is not None and audit_path is not None
            if effective_verify.get("recalc"):
                warnings.append(
                    {
                        "type": "excel_expense_recalc_ignored",
                        "message": "excel_batch 已在写入时重算；不再向 verifier 传 --recalc。",
                    }
                )
            verify_cmd = _verification_command(
                audit_path,
                temp_out,
                prepared["template_path"],
                effective_verify,
                already_recalculated=True,
            )
            if effective_verify["allowPlaceholders"]:
                warnings.append({
                    "type": "excel_expense_placeholders_skipped",
                    "message": "已按配置跳过全部占位符检查。仅接受模板原文请改用 allowExistingPlaceholders。",
                })
            result["verificationCommand"] = verify_cmd
            try:
                verify_proc = run_process(verify_cmd)
            except Exception as exc:
                result["failures"].append(
                    {
                        "type": "excel_expense_verify_exception",
                        "message": f"调用填后审核失败：{exc}",
                    }
                )
                return _finish_expense_result(result, require_tie, started, False, 1)
            verification = _parse_json_output(verify_proc.stdout)
            if not isinstance(verification, dict):
                result["failures"].append(
                    {
                        "type": "excel_expense_verify_output_invalid",
                        "message": (
                            f"填后审核未返回 JSON 对象（退出码 {verify_proc.returncode}）。"
                        ),
                    }
                )
                result["verification"] = {
                    "passed": False,
                    "parseError": True,
                    "exitCode": verify_proc.returncode,
                    "redacted": True,
                }
                return _finish_expense_result(result, require_tie, started, False, 1)
            return _finalize_verified_job(
                prepared,
                verification=verification,
                verify_exit_code=verify_proc.returncode,
            )
        except _FillError as exc:
            result["failures"].append(
                {"type": exc.failure_type, "message": exc.message}
            )
            return _finish_expense_result(
                result, require_tie, started, False, exc.exit_code
            )
        except Exception as exc:
            result["failures"].append(
                {
                    "type": "excel_expense_unexpected_error",
                    "message": f"{type(exc).__name__}: {_sanitize_text(exc)}",
                }
            )
            return _finish_expense_result(result, require_tie, started, False, 2)


def fill_expense_from_args(args: Any) -> dict[str, Any]:
    return fill_expense(
        **_excel_options(args),
        prior_data=getattr(args, "prior_data", None),
        toc_overrides=getattr(args, "toc_set", None),
        expense_home=getattr(args, "expense_home", None),
        node=getattr(args, "node", None),
        allow_expense_warnings=bool(getattr(args, "allow_expense_warnings", False)),
    )
