"""Bind ordered verify-batch results to staged workbooks before finalization."""

from __future__ import annotations

import json
import os
import sys
from collections import Counter
from pathlib import Path

from .errors import _FillError
from .excel_common import _parse_json_output
from .excel_fill import _finalize_cells_verified_job, _finish_cells_result
from .expense_fill import _finalize_verified_job, _finish_expense_result, _sanitize_text


def _template_identity(job):
    # A registered subject has a separate snapshot per job, but the same source.
    original = job["result"].get("template")
    return os.path.normcase(str(original or job["template_path"]))


def _manifest_jobs(group, root, number):
    counts = Counter(_template_identity(job) for job in group
                     if not job["effective_verify"].get("cacheDir"))
    shared = root / f"verify-cache-{number}"
    if any(n > 1 for n in counts.values()):
        shared.mkdir(parents=True, exist_ok=True)
    items = []
    for job in group:
        config = job["effective_verify"]
        cache = config["cacheDir"]
        if not cache and counts[_template_identity(job)] > 1:
            cache = str(shared)
        items.append({
            "delivered": str(job["temp_out"]),
            "template": str(job["template_path"]),
            "staleYears": config["staleYears"],
            "cutoff": config["cutoff"],
            "tieout": config["tieout"],
            "allowPlaceholders": config["allowPlaceholders"],
            "cacheDir": cache,
        })
    return items


def _reject(job, failure_type, message, code=1, *, parse_code=None):
    result = job["result"]
    result["failures"].append({"type": failure_type, "message": message})
    if parse_code is not None:
        result["verification"] = {
            "passed": False, "parseError": True, "exitCode": parse_code, "redacted": True,
        }
    if job.get("job_kind") == "cells":
        return _finish_cells_result(result, job["started"], False, code)
    return _finish_expense_result(result, job["require_tie"], job["started"], False, code)


def _invalid(job, message, code=2):
    kind = ("excel_verify_output_invalid" if job.get("job_kind") == "cells"
            else "excel_expense_verify_output_invalid")
    return _reject(job, kind, message, parse_code=code)


def _matches_job(report, expected):
    if not isinstance(report, dict):
        return False
    code = report.get("exitCode")
    if type(code) is not int or code not in (0, 1) or report.get("passed") is not (code == 0):
        return False
    for field in ("delivered", "template"):
        value = report.get(field)
        if not isinstance(value, str) or not value:
            return False
        if Path(value).resolve() != Path(expected[field]).resolve():
            return False
    return True


def _finalize(job, report, expected):
    cells = job.get("job_kind") == "cells"
    try:
        if not _matches_job(report, expected):
            return _invalid(job, "verify-batch 单项的文件、模板、passed 或 exitCode 与任务不一致。")
        finalize = _finalize_cells_verified_job if cells else _finalize_verified_job
        return finalize(job, verification=report, verify_exit_code=report["exitCode"])
    except _FillError as exc:
        return _reject(job, exc.failure_type, exc.message, exc.exit_code)
    except Exception as exc:
        kind = "excel_unexpected_error" if cells else "excel_expense_unexpected_error"
        return _reject(job, kind, f"{type(exc).__name__}: {_sanitize_text(exc)}", 2)


def _verify_group(group, root, number, run_process):
    jobs = _manifest_jobs(group, root, number)
    path = root / f"verify-batch-manifest-{number}.json"
    path.write_text(json.dumps({"jobs": jobs}, ensure_ascii=False), encoding="utf-8")
    command = [sys.executable, "-B", str(group[0]["audit_path"]), "verify-batch",
               "--manifest", str(path), "--full-results"]
    for job in group:
        job["result"]["verificationCommand"] = command
    try:
        proc = run_process(command)
    except Exception as exc:
        message = f"调用填后审核失败：{_sanitize_text(exc)}"
        for job in group:
            kind = ("excel_verify_exception" if job.get("job_kind") == "cells"
                    else "excel_expense_verify_exception")
            yield _reject(job, kind, message)
        return

    payload = _parse_json_output(proc.stdout)
    reports = payload.get("results") if isinstance(payload, dict) else None
    # Exit 1 is normal for mixed batches. Keep good jobs independent of rejected siblings.
    if (proc.returncode not in (0, 1) or not isinstance(reports, list)
            or len(reports) != len(group) or payload.get("passed") is not (proc.returncode == 0)):
        message = f"verify-batch 返回状态或任务数量不一致（退出码 {proc.returncode}）。"
        for job in group:
            yield _invalid(job, message, proc.returncode or 2)
        return
    for job, report, expected in zip(group, reports, jobs):
        yield _finalize(job, report, expected)


def verify_groups(pending_verify, batch_root, results, run_process):
    """Run one command per verifier and restore original job order."""
    groups = {}
    for prepared in pending_verify:
        audit_path = prepared["audit_path"]
        assert audit_path is not None
        effective_verify = prepared["effective_verify"]
        assert effective_verify is not None
        result = prepared["result"]
        if prepared.get("job_kind") == "expense":
            if effective_verify.get("recalc"):
                result["warnings"].append(
                    {
                        "type": "excel_expense_recalc_ignored",
                        "message": (
                            "excel_batch 已在写入时重算；不再向 verifier 传 --recalc。"
                        ),
                    }
                )
            if effective_verify["allowPlaceholders"]:
                result["warnings"].append(
                    {
                        "type": "excel_expense_placeholders_skipped",
                        "message": (
                            "已按配置跳过全部占位符检查。仅接受模板原文请改用 "
                            "allowExistingPlaceholders。"
                        ),
                    }
                )
        key = os.path.normcase(str(audit_path))
        groups.setdefault(key, []).append(prepared)

    for number, group in enumerate(groups.values(), start=1):
        for job, outcome in zip(group, _verify_group(group, batch_root, number, run_process)):
            results[job["index"]] = outcome
    return len(groups)
