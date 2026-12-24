"""Batch Excel filling and independent audit in a small number of process calls.

The public entry point accepts the same job vocabulary as ``fill_expense``.
Planning and finalization still happen per job, while the Excel COM write and
the independent verifier run once per group.
"""

from __future__ import annotations

import json
import os
import sys
import tempfile
import time
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

from .errors import _FillError
from .excel_common import _install_checked_workbook, _parse_json_output
from .excel_fill import (
    _finish_cells_result,
    _init_cells_result,
    _prepare_cells_job,
    _validate_cells_patch_item,
)
from .expense_fill import (
    _finalize_prepared_expense_plan,
    _finish_expense_result,
    _init_expense_result,
    _prepare_expense_job,
    _resolve_powershell,
    _sanitize_text,
    _validate_excel_write_item,
    _finalize_no_verify_job,
)
from .excel_daemon import run_excel_batch_command
from .runner import run_process
from .batch_verification import _template_identity, verify_groups
from .batch_source import BatchLedgers


_PATH_FIELDS = (
    "template",
    "data",
    "out",
    "profile",
    "priorData",
    "prior_data",
    "tieout",
    "cacheDir",
    "cache_dir",
    "verifier",
    "expenseHome",
    "expense_home",
)
_REQUIRED_FIELDS = ("template", "data", "out", "profile")


def _pick(item: Mapping[str, Any], *keys: str) -> Any:
    for key in keys:
        if key in item:
            return item[key]
    return None


def _has_key(item: Mapping[str, Any], *keys: str) -> bool:
    return any(key in item for key in keys)


def _text(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    return text or None


def _timestamp() -> float:
    return time.perf_counter()


def _batch_failure(
    failure_type: str,
    message: str,
    *,
    started: float | None = None,
) -> dict[str, Any]:
    elapsed = 0 if started is None else int((time.perf_counter() - started) * 1000)
    return {
        "command": "fill-batch",
        "passed": False,
        "exitCode": 2,
        "total": 0,
        "passedCount": 0,
        "failedCount": 0,
        "patchBatchCalls": 0,
        "excelBatchCalls": 0,
        "verifyBatchCalls": 0,
        "baselineRecalcsSaved": 0,
        "results": [],
        "failures": [{"type": failure_type, "message": message}],
        "elapsedMs": elapsed,
    }


def _resolve_item_paths(item: Mapping[str, Any]) -> dict[str, Path]:
    return {
        "template": Path(str(item["template"])).expanduser().resolve(),
        "data": Path(str(item["data"])).expanduser().resolve(),
        "out": Path(str(item["out"])).expanduser().resolve(),
        "profile": Path(str(item["profile"])).expanduser().resolve(),
    }


def _fail_job(
    result: dict[str, Any],
    failure_type: str,
    message: str,
    *,
    require_tie: bool,
    started: float,
    exit_code: int = 2,
) -> dict[str, Any]:
    result["failures"].append({"type": failure_type, "message": message})
    return _finish_expense_result(
        result, require_tie, started, False, exit_code
    )


_JOB_FLAGS = (
    "verify", "dryRun", "dry_run", "overwrite", "requireTie", "require_tie",
    "allowPlaceholders", "allow_placeholders", "recalc",
    "allowExpenseWarnings", "allow_expense_warnings",
)


def _years(value: Any) -> Sequence[Any]:
    if value is None or value == "":
        return ()
    if isinstance(value, (str, int)):
        return [value]
    if isinstance(value, Sequence):
        return list(value)
    return (value,)


def _profile_is_cells(path: Path) -> bool:
    try:
        with path.open("r", encoding="utf-8-sig") as handle:
            data = json.load(handle)
    except Exception:
        return False
    return isinstance(data, Mapping) and data.get("kind") == "cells"


def _item_cache_dir(item: Mapping[str, Any], batch_cache_dir: str | None) -> str | None:
    if _has_key(item, "cacheDir", "cache_dir"):
        value = _text(_pick(item, "cacheDir", "cache_dir"))
        if value is not None:
            return value
    return batch_cache_dir


def fill_excel_batch(
    jobs: Sequence[Mapping[str, Any]],
    *,
    dry_run: bool = False,
    overwrite: bool = False,
    verify: bool = True,
    require_tie: bool = False,
    verifier: str | Path | None = None,
    expense_home: str | Path | None = None,
    node: str | Path | None = None,
    allow_expense_warnings: bool = False,
    cache_dir: str | None = None,
    excel_chunk_size: int | None = 25,
    excel_daemon: bool = False,
) -> dict[str, Any]:
    """Fill and audit multiple workbooks, isolating every job's failure."""

    batch_started = _timestamp()
    if excel_chunk_size is not None and not (
        type(excel_chunk_size) is int and excel_chunk_size >= 1
    ):
        return _batch_failure(
            "excel_batch_chunk_size_invalid",
            "excel_chunk_size 必须是大于等于 1 的整数。",
            started=batch_started,
        )
    if (
        jobs is None
        or isinstance(jobs, (str, bytes))
        or not isinstance(jobs, Sequence)
        or len(jobs) == 0
    ):
        return _batch_failure(
            "excel_batch_empty",
            "jobs 必须是非空数组。",
            started=batch_started,
        )
    items = list(jobs)
    total = len(items)
    results: list[dict[str, Any] | None] = [None] * total
    items_by_index: dict[int, Mapping[str, Any]] = {}
    resolved_by_index: dict[int, dict[str, Path]] = {}
    pending: list[int] = []

    # Stage 0: cheap job-shape checks and duplicate output detection.
    for index, item in enumerate(items):
        if not isinstance(item, Mapping):
            started = _timestamp()
            result = _init_expense_result(None, None, None, None)
            results[index] = _fail_job(
                result,
                "excel_batch_job_invalid",
                f"jobs[{index}] 必须是对象。",
                require_tie=require_tie,
                started=started,
            )
            continue
        missing = [
            key for key in _REQUIRED_FIELDS
            if not _text(item.get(key))
        ]
        invalid = [key for key in _JOB_FLAGS if key in item and not isinstance(item[key], bool)]
        if missing or invalid:
            started = _timestamp()
            result = _init_expense_result(
                _text(item.get("template")),
                _text(item.get("data")),
                _text(item.get("out")),
                _text(item.get("profile")),
            )
            results[index] = _fail_job(
                result,
                "excel_batch_job_invalid",
                (f"jobs[{index}] 缺少必填字段：{', '.join(missing)}。" if missing
                 else f"jobs[{index}] 以下字段必须是布尔值：{', '.join(invalid)}。"),
                require_tie=require_tie,
                started=started,
            )
            continue
        try:
            paths = _resolve_item_paths(item)
        except Exception as exc:
            started = _timestamp()
            result = _init_expense_result(
                _text(item.get("template")),
                _text(item.get("data")),
                _text(item.get("out")),
                _text(item.get("profile")),
            )
            results[index] = _fail_job(
                result,
                "excel_batch_job_invalid",
                f"jobs[{index}] 路径无效：{_sanitize_text(exc)}。",
                require_tie=require_tie,
                started=started,
            )
            continue
        items_by_index[index] = item
        resolved_by_index[index] = paths
        if not (dry_run or bool(_pick(item, "dryRun", "dry_run"))):
            pending.append(index)

    collisions: dict[str, list[int]] = {}
    for index in pending:
        out_path = resolved_by_index[index]["out"]
        key = os.path.normcase(str(out_path))
        collisions.setdefault(key, []).append(index)
    collided: set[int] = set()
    for output_key, indexes in collisions.items():
        if len(indexes) < 2:
            continue
        collided.update(indexes)
    for index in sorted(collided):
        paths = resolved_by_index[index]
        started = _timestamp()
        result = _init_expense_result(
            paths["template"], paths["data"], paths["out"], paths["profile"]
        )
        results[index] = _fail_job(
            result,
            "excel_batch_duplicate_output",
            f"jobs[{index}] 与其他任务写入同一输出路径：{paths['out']}；该任务未执行。",
            require_tie=require_tie,
            started=started,
        )

    with tempfile.TemporaryDirectory(prefix="quickfill-batch-") as tmp:
        batch_root = Path(tmp)
        prepared_jobs: list[dict[str, Any]] = []
        cells_prepared: list[dict[str, Any]] = []

        # Stage 1: plan and stage each job in its own directory.
        deferred_expense: list[dict[str, Any]] = []
        ledgers = BatchLedgers(paths["data"] for paths in resolved_by_index.values())
        for index in range(total):
            if results[index] is not None:
                continue
            item = items_by_index[index]
            paths = resolved_by_index[index]
            job_root = batch_root / f"job_{index:04d}"
            job_root.mkdir(parents=True, exist_ok=False)
            started = _timestamp()
            cells = _profile_is_cells(paths["profile"])
            init = _init_cells_result if cells else _init_expense_result
            result = init(paths["template"], paths["data"], paths["out"], paths["profile"])
            common = dict(
                template_path=paths["template"],
                data_path=paths["data"],
                out_path=paths["out"],
                profile_path=paths["profile"],
                temp_root=job_root,
                started=started,
                dry_run=dry_run or bool(_pick(item, "dryRun", "dry_run")),
                overwrite=overwrite or item.get("overwrite", False),
                verify=item.get("verify", verify),
                stale_years=_years(_pick(item, "staleYears", "stale_years")),
                cutoff=item.get("cutoff"),
                tieout=item.get("tieout"),
                cache_dir=_item_cache_dir(item, cache_dir),
                allow_placeholders=bool(_pick(item, "allowPlaceholders", "allow_placeholders")),
                recalc=item.get("recalc", False),
                verifier=item.get("verifier", verifier),
                require_tie=require_tie or bool(_pick(item, "requireTie", "require_tie")),
            )
            if cells:
                prepared = _prepare_cells_job(result, **common)
            else:
                prepared = _prepare_expense_job(
                    result, **common,
                    run_process_fn=run_process,
                    resolve_powershell_fn=_resolve_powershell,
                    ledgers=ledgers,
                    prior_data=_pick(item, "priorData", "prior_data"),
                    toc_overrides=_pick(item, "tocOverrides", "toc_overrides", "toc"),
                    expense_home=item.get("expenseHome", item.get("expense_home", expense_home)),
                    node=item.get("node", node),
                    allow_expense_warnings=allow_expense_warnings or bool(
                        _pick(item, "allowExpenseWarnings", "allow_expense_warnings")
                    ),
                    defer_adapter=True,
                )
            results[index] = prepared["result"]
            if not prepared.get("finished"):
                prepared["index"] = index
                prepared["job_kind"] = "cells" if cells else "expense"
                if prepared.get("deferred_adapter"):
                    deferred_expense.append(prepared)
                else:
                    queue = cells_prepared if cells else prepared_jobs
                    queue.append(prepared)

        del ledgers  # Do not retain source rows during Excel writes or verification.
        expense_adapter_calls = 0
        expense_journal_cache_hits = 0
        if deferred_expense:
            adapter_groups: dict[tuple[str, str], list[dict[str, Any]]] = {}
            for prep in deferred_expense:
                key = (
                    os.path.normcase(str(prep["node_path"])),
                    os.path.normcase(str(prep["adapter_path"])),
                )
                adapter_groups.setdefault(key, []).append(prep)
            for grp_num, grp in enumerate(adapter_groups.values(), start=1):
                node_exe = grp[0]["node_path"]
                adapter_js = grp[0]["adapter_path"]
                expense_adapter_calls += 1
                if len(grp) == 1:
                    prep = grp[0]
                    req_path = prep["temp_root"] / "adapter-request.json"
                    plan_path = prep["temp_root"] / "adapter-plan.json"
                    req_path.write_text(
                        json.dumps(prep["adapter_request"], ensure_ascii=False),
                        encoding="utf-8",
                    )
                    cmd = [node_exe, str(adapter_js), "--request", str(req_path), "--plan", str(plan_path)]
                    prep["result"]["fill"]["adapterCommand"] = cmd
                    proc = None
                    try:
                        proc = run_process(cmd)
                    except Exception as exc:
                        prep["result"]["failures"].append(
                            {"type": "excel_expense_adapter_exception", "message": f"调用 expense 适配器失败：{exc}"}
                        )
                        results[prep["index"]] = _finish_expense_result(
                            prep["result"], prep["require_tie"], prep["started"], False, 1
                        )
                        continue
                    plan_obj = _parse_json_output(plan_path.read_text(encoding="utf-8")) if plan_path.is_file() else None
                    finalized = _finalize_prepared_expense_plan(
                        prep, plan_obj, proc.returncode, stderr=proc.stderr or ""
                    )
                    results[prep["index"]] = finalized["result"]
                    if not finalized.get("finished"):
                        prepared_jobs.append(finalized)
                else:
                    breq_path = batch_root / f"expense-adapter-batch-req-{grp_num}.json"
                    bplan_path = batch_root / f"expense-adapter-batch-plan-{grp_num}.json"
                    breq_path.write_text(
                        json.dumps({"requests": [p["adapter_request"] for p in grp]}, ensure_ascii=False),
                        encoding="utf-8",
                    )
                    cmd = [node_exe, str(adapter_js), "--batch-request", str(breq_path), "--batch-plan", str(bplan_path)]
                    for prep in grp:
                        prep["result"]["fill"]["adapterCommand"] = cmd
                    proc = None
                    try:
                        proc = run_process(cmd)
                    except Exception as exc:
                        msg = f"调用 expense 适配器失败：{exc}"
                        for prep in grp:
                            prep["result"]["failures"].append({"type": "excel_expense_adapter_exception", "message": msg})
                            results[prep["index"]] = _finish_expense_result(
                                prep["result"], prep["require_tie"], prep["started"], False, 1
                            )
                        continue
                    payload_b = _parse_json_output(bplan_path.read_text(encoding="utf-8")) if bplan_path.is_file() else None
                    batch_items = payload_b.get("results") if isinstance(payload_b, dict) else None
                    if not isinstance(batch_items, list) or len(batch_items) != len(grp) or proc.returncode != 0:
                        detail = _sanitize_text(proc.stderr[-1000:]) if proc.stderr else ""
                        msg = "expense 批处理适配器未返回完整 plan JSON"
                        if detail:
                            msg += f"：{detail}"
                        for prep in grp:
                            prep["result"]["failures"].append({"type": "excel_expense_adapter_failed", "message": msg})
                            results[prep["index"]] = _finish_expense_result(
                                prep["result"], prep["require_tie"], prep["started"], False, 2
                            )
                        continue
                    if isinstance(payload_b.get("cacheHits"), int):
                        expense_journal_cache_hits += payload_b["cacheHits"]
                    for prep, bitem in zip(grp, batch_items):
                        plan_obj = bitem.get("plan") if isinstance(bitem, dict) else None
                        exit_c = bitem.get("exitCode", 1) if isinstance(bitem, dict) else 1
                        finalized = _finalize_prepared_expense_plan(prep, plan_obj, exit_c)
                        results[prep["index"]] = finalized["result"]
                        if not finalized.get("finished"):
                            prepared_jobs.append(finalized)

        patch_batch_calls = 0
        excel_batch_calls = 0
        baseline_recalcs_saved = 0
        pending_verify: list[dict[str, Any]] = []
        cells_recalc: list[dict[str, Any]] = []

        # Stage 2A: all cells patches share one xlsx_fast patch-batch call.
        cells_patch_groups: dict[str, list[dict[str, Any]]] = {}
        for prepared in cells_prepared:
            key = os.path.normcase(str(prepared["xlsx_fast"]))
            cells_patch_groups.setdefault(key, []).append(prepared)

        for group_number, patch_group in enumerate(
            cells_patch_groups.values(), start=1
        ):
            manifest_jobs = [
                {
                    "template": str(prepared["template_path"]),
                    "output": str(prepared["temp_out"]),
                    "updates": prepared["plan"]["ops"],
                }
                for prepared in patch_group
            ]
            patch_manifest = (
                batch_root / f"xlsx-patch-manifest-{group_number}.json"
            )
            patch_manifest.write_text(
                json.dumps({"jobs": manifest_jobs}, ensure_ascii=False),
                encoding="utf-8",
            )
            patch_cmd = [
                sys.executable,
                "-B",
                str(patch_group[0]["xlsx_fast"]),
                "patch-batch",
                "--manifest",
                str(patch_manifest),
            ]
            for prepared in patch_group:
                prepared["result"]["fill"]["command"] = patch_cmd
                prepared["result"]["fill"]["attempted"] = True
            patch_batch_calls += 1

            patch_proc = None
            patch_error: tuple[str, str] | None = None
            try:
                patch_proc = run_process(patch_cmd)
            except Exception as exc:
                patch_error = (
                    "excel_engine_exception",
                    f"调用 xlsx_fast 失败：{_sanitize_text(exc)}",
                )

            patch_results: list[Any] | None = None
            if patch_error is None and patch_proc is not None:
                patch_report = _parse_json_output(patch_proc.stdout)
                if patch_report is None:
                    detail = (
                        _sanitize_text(patch_proc.stderr[-1000:])
                        if patch_proc.stderr
                        else ""
                    )
                    message = (
                        "xlsx_fast patch-batch 未返回可解析 JSON"
                        f"（退出码 {patch_proc.returncode}）"
                    )
                    if detail:
                        message += f"：{detail}"
                    patch_error = ("excel_engine_failed", message)
                else:
                    candidate = patch_report.get("results")
                    if not isinstance(candidate, list):
                        patch_error = (
                            "excel_engine_failed",
                            str(
                                patch_report.get("error")
                                or "xlsx_fast patch-batch 任务记录不完整。"
                            ),
                        )
                    else:
                        patch_results = candidate

            if patch_error is not None or patch_results is None:
                failure_type, message = patch_error or (
                    "excel_engine_failed",
                    "xlsx_fast patch-batch 任务记录不完整。",
                )
                for prepared in patch_group:
                    result = prepared["result"]
                    result["failures"].append(
                        {"type": failure_type, "message": message}
                    )
                    results[prepared["index"]] = _finish_cells_result(
                        result, prepared["started"], False, 1
                    )
                continue

            for position, prepared in enumerate(patch_group):
                result = prepared["result"]
                try:
                    item = (
                        patch_results[position]
                        if position < len(patch_results)
                        else None
                    )
                    _validate_cells_patch_item(
                        item,
                        prepared["plan"],
                        prepared["temp_out"],
                        result,
                        patch_proc.returncode,
                        patch_proc.stdout,
                        patch_proc.stderr,
                    )
                except _FillError as exc:
                    result["failures"].append(
                        {"type": exc.failure_type, "message": exc.message}
                    )
                    results[prepared["index"]] = _finish_cells_result(
                        result, prepared["started"], False, exc.exit_code
                    )
                    continue
                except Exception as exc:
                    result["failures"].append(
                        {
                            "type": "excel_unexpected_error",
                            "message": (
                                f"{type(exc).__name__}: "
                                f"{_sanitize_text(exc)}"
                            ),
                        }
                    )
                    results[prepared["index"]] = _finish_cells_result(
                        result, prepared["started"], False, 2
                    )
                    continue

                if not prepared["verify"]:
                    try:
                        _install_checked_workbook(
                            prepared["temp_out"],
                            prepared["out_path"],
                            prepared["overwrite"],
                            prepared["plan"]["expected"],
                            result,
                            expected_blank=prepared["plan"].get("skippedZeroTargets", ()),
                        )
                        results[prepared["index"]] = _finish_cells_result(
                            result, prepared["started"], True, 0
                        )
                    except _FillError as exc:
                        result["failures"].append(
                            {
                                "type": exc.failure_type,
                                "message": exc.message,
                            }
                        )
                        results[prepared["index"]] = _finish_cells_result(
                            result,
                            prepared["started"],
                            False,
                            exc.exit_code,
                        )
                    except Exception as exc:
                        result["failures"].append(
                            {
                                "type": "excel_unexpected_error",
                                "message": (
                                    f"{type(exc).__name__}: "
                                    f"{_sanitize_text(exc)}"
                                ),
                            }
                        )
                        results[prepared["index"]] = _finish_cells_result(
                            result, prepared["started"], False, 2
                        )
                    continue

                effective_verify = prepared["effective_verify"]
                if effective_verify.get("recalc") is True:
                    recalc_error: tuple[str, str, int] | None = None
                    powershell: str | None = None
                    batch_path: Path | None = None
                    if os.name != "nt":
                        recalc_error = (
                            "excel_recalc_requires_windows",
                            "cells 重算依赖 Excel COM，只能在 Windows 上执行。",
                            2,
                        )
                    else:
                        powershell = _resolve_powershell()
                        if powershell is None:
                            recalc_error = (
                                "excel_recalc_powershell_missing",
                                "找不到 PowerShell；cells 重算需要它调用 excel_batch.ps1。",
                                2,
                            )
                        else:
                            batch_path = (
                                prepared["audit_verify"].parent
                                / "excel_batch.ps1"
                            )
                            if not batch_path.is_file():
                                recalc_error = (
                                    "excel_recalc_engine_missing",
                                    "找不到 excel_batch.ps1；cells 重算无法执行。",
                                    2,
                                )
                    if recalc_error is not None:
                        failure_type, message, code = recalc_error
                        result["failures"].append(
                            {"type": failure_type, "message": message}
                        )
                        results[prepared["index"]] = _finish_cells_result(
                            result, prepared["started"], False, code
                        )
                        continue
                    prepared["batch_path"] = batch_path
                    prepared["powershell"] = powershell
                    prepared["recalc_out"] = (
                        prepared["temp_root"] / "recalculated.xlsx"
                    )
                    cells_recalc.append(prepared)
                else:
                    pending_verify.append(prepared)

        # Stage 2B: group by writer tool, one manifest and one COM session per group.
        write_groups: dict[
            tuple[str, str], list[tuple[str, dict[str, Any]]]
        ] = {}
        for prepared in prepared_jobs:
            batch_path = prepared["batch_path"]
            powershell = prepared["powershell"]
            assert batch_path is not None and powershell is not None
            key = (os.path.normcase(str(batch_path)), str(powershell))
            write_groups.setdefault(key, []).append(("expense", prepared))
        for prepared in cells_recalc:
            batch_path = prepared["batch_path"]
            powershell = prepared["powershell"]
            assert batch_path is not None and powershell is not None
            key = (os.path.normcase(str(batch_path)), str(powershell))
            write_groups.setdefault(key, []).append(("cells", prepared))

        write_chunks: list[
            tuple[int, int, list[tuple[str, dict[str, Any]]]]
        ] = []
        for group_number, group_entries in enumerate(
            write_groups.values(), start=1
        ):
            chunk_step = (
                len(group_entries)
                if excel_chunk_size is None
                else excel_chunk_size
            )
            for chunk_number, offset in enumerate(
                range(0, len(group_entries), chunk_step), start=1
            ):
                write_chunks.append(
                    (
                        group_number,
                        chunk_number,
                        group_entries[offset : offset + chunk_step],
                    )
                )

        verified_baseline_cache: dict[str, tuple[dict[str, Any], Path]] = {}
        for group_number, chunk_number, group_entries in write_chunks:
            manifest_jobs: list[dict[str, Any]] = []
            baseline_cache: dict[str, tuple[int, Path]] = {}
            for entry_kind, prepared in group_entries:
                if entry_kind == "cells":
                    write_index = len(manifest_jobs)
                    manifest_jobs.append(
                        {
                            "templatePath": str(prepared["temp_out"]),
                            "outputPath": str(prepared["recalc_out"]),
                            "sheets": [],
                            "recalculate": "full",
                        }
                    )
                    prepared["_manifest_write_idx"] = write_index
                    prepared["_manifest_entry_kind"] = "cells"
                    continue
                result = prepared["result"]
                plan_obj = prepared["plan_obj"]
                temp_out = prepared["temp_out"]
                template_path = prepared["template_path"]
                entry: dict[str, Any] = {
                    "templatePath": str(template_path),
                    "outputPath": str(temp_out),
                    "sheets": plan_obj["jobs"],
                    "recalculate": "full",
                }
                for flag in ("show", "hide"):
                    if (
                        isinstance(plan_obj.get(flag), list)
                        and plan_obj[flag]
                    ):
                        entry[flag] = plan_obj[flag]
                baseline_index: int | None = None
                shared_baseline_item: dict[str, Any] | None = None
                accepted = (
                    prepared["accepted_existing_errors"]
                    if prepared["verify"]
                    else []
                )
                if prepared["verify"] and accepted:
                    template_key = _template_identity(prepared)
                    verified_hit = verified_baseline_cache.get(template_key)
                    if verified_hit is not None and verified_hit[1].is_file():
                        shared_baseline_item, shared_baseline_path = verified_hit
                        prepared["baseline_path"] = shared_baseline_path
                        baseline_recalcs_saved += 1
                    else:
                        shared_baseline = baseline_cache.get(template_key)
                        if shared_baseline is None:
                            baseline_index = len(manifest_jobs)
                            manifest_jobs.append(
                                {
                                    "templatePath": str(template_path),
                                    "outputPath": str(prepared["baseline_path"]),
                                    "sheets": [],
                                    "recalculate": "full",
                                }
                            )
                            baseline_cache[template_key] = (
                                baseline_index,
                                prepared["baseline_path"],
                            )
                        else:
                            baseline_index, shared_baseline_path = shared_baseline
                            prepared["baseline_path"] = shared_baseline_path
                            baseline_recalcs_saved += 1
                write_index = len(manifest_jobs)
                manifest_jobs.append(entry)
                prepared["_manifest_baseline_idx"] = baseline_index
                prepared["_shared_baseline_item"] = shared_baseline_item
                prepared["_manifest_write_idx"] = write_index
                prepared["_manifest_entry_kind"] = "expense"

            manifest_path = (
                batch_root
                / f"excel-batch-manifest-{group_number}-{chunk_number}.json"
            )
            manifest_path.write_text(
                json.dumps({"jobs": manifest_jobs}, ensure_ascii=False),
                encoding="utf-8",
            )
            batch_path = group_entries[0][1]["batch_path"]
            powershell = group_entries[0][1]["powershell"]
            assert batch_path is not None and powershell is not None
            engine_cmd = [
                str(powershell),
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
            for _entry_kind, prepared in group_entries:
                prepared["result"]["fill"]["command"] = engine_cmd
                prepared["result"]["fill"]["attempted"] = True
            excel_batch_calls += 1

            engine_proc = None
            engine_error_kind: str | None = None
            engine_error_message: str | None = None
            engine_meta: dict[str, Any] = {}
            chunk_warnings: list[dict[str, Any]] = []
            try:
                engine_cmd, engine_proc, engine_meta = (
                    run_excel_batch_command(
                        manifest_path=manifest_path,
                        batch_path=batch_path,
                        powershell=powershell,
                        excel_daemon=excel_daemon,
                        run_process_fn=run_process,
                        warnings=chunk_warnings,
                    )
                )
            except Exception as exc:
                engine_error_kind = "exception"
                engine_error_message = (
                    f"调用 excel_batch 失败：{_sanitize_text(exc)}"
                )

            for _entry_kind, prepared in group_entries:
                result = prepared["result"]
                result["fill"]["command"] = engine_cmd
                if chunk_warnings:
                    result["warnings"].extend(
                        dict(warning) for warning in chunk_warnings
                    )
                if engine_meta.get("engineMode") == "daemon":
                    result["fill"]["engineMode"] = "daemon"
                    if engine_meta.get("daemonPid") is not None:
                        result["fill"]["daemonPid"] = engine_meta["daemonPid"]

            engine_results: list[Any] | None = None
            if engine_error_kind is None and engine_proc is not None:
                engine_report = _parse_json_output(engine_proc.stdout)
                if engine_report is None:
                    detail = (
                        _sanitize_text(engine_proc.stderr[-1000:])
                        if engine_proc.stderr
                        else ""
                    )
                    message = (
                        "excel_batch 未返回可解析 JSON"
                        f"（退出码 {engine_proc.returncode}）"
                    )
                    if detail:
                        message += f"：{detail}"
                    engine_error_kind = "failed"
                    engine_error_message = message
                else:
                    candidate = engine_report.get("results")
                    if (
                        not isinstance(candidate, list)
                        or len(candidate) != len(manifest_jobs)
                    ):
                        engine_error_kind = "failed"
                        engine_error_message = "excel_batch 任务记录不完整。"
                    else:
                        engine_results = candidate

            if engine_error_kind is not None or engine_results is None:
                kind = engine_error_kind or "failed"
                message = (
                    engine_error_message or "excel_batch 任务记录不完整。"
                )
                for entry_kind, prepared in group_entries:
                    result = prepared["result"]
                    if entry_kind == "cells":
                        failure_type = (
                            "excel_recalc_engine_exception"
                            if kind == "exception"
                            else "excel_recalc_engine_failed"
                        )
                    else:
                        failure_type = (
                            "excel_expense_engine_exception"
                            if kind == "exception"
                            else "excel_expense_engine_failed"
                        )
                    result["failures"].append(
                        {"type": failure_type, "message": message}
                    )
                    if entry_kind == "cells":
                        results[prepared["index"]] = _finish_cells_result(
                            result, prepared["started"], False, 1
                        )
                    else:
                        results[prepared["index"]] = _finish_expense_result(
                            result,
                            prepared["require_tie"],
                            prepared["started"],
                            False,
                            1,
                        )
                continue

            for entry_kind, prepared in group_entries:
                result = prepared["result"]
                if entry_kind == "cells":
                    try:
                        item = engine_results[prepared["_manifest_write_idx"]]
                        if not isinstance(item, dict):
                            _fail(
                                "excel_recalc_failed",
                                "excel_batch 重算任务记录不完整。",
                                exit_code=1,
                            )
                        result["fill"]["engineExitCode"] = (
                            engine_proc.returncode
                        )
                        result["fill"]["engineReportedErrorCount"] = (
                            item.get("errorCount")
                        )
                        result["fill"]["engineFormulaCount"] = (
                            item.get("formulaCount")
                        )
                        result["fill"]["engineElapsedMs"] = item.get(
                            "elapsedMs"
                        )
                        if item.get("error"):
                            result["fill"]["engineError"] = _sanitize_text(
                                item.get("error")
                            )
                        if item.get("writtenCells") != 0:
                            _fail(
                                "excel_recalc_failed",
                                "excel_batch 重算任务写入格数不是 0"
                                f"（{item.get('writtenCells')}）；未按成功处理。",
                                exit_code=1,
                            )
                        if not isinstance(item.get("errorCount"), int):
                            _fail(
                                "excel_recalc_failed",
                                "excel_batch 重算任务缺少整数 errorCount。",
                                exit_code=1,
                            )
                        recalc_out = prepared["recalc_out"]
                        if not recalc_out.is_file():
                            _fail(
                                "excel_recalc_failed",
                                "excel_batch 未生成重算输出文件。",
                                exit_code=1,
                            )
                        prepared["temp_out"] = recalc_out
                        pending_verify.append(prepared)
                    except _FillError as exc:
                        result["failures"].append(
                            {"type": exc.failure_type, "message": exc.message}
                        )
                        results[prepared["index"]] = _finish_cells_result(
                            result,
                            prepared["started"],
                            False,
                            exc.exit_code,
                        )
                    except Exception as exc:
                        result["failures"].append(
                            {
                                "type": "excel_unexpected_error",
                                "message": (
                                    f"{type(exc).__name__}: "
                                    f"{_sanitize_text(exc)}"
                                ),
                            }
                        )
                        results[prepared["index"]] = _finish_cells_result(
                            result, prepared["started"], False, 2
                        )
                    continue
                try:
                    baseline_index = prepared.get("_manifest_baseline_idx")
                    baseline_item = (
                        engine_results[baseline_index]
                        if baseline_index is not None
                        else prepared.get("_shared_baseline_item")
                    )
                    baseline_errors, expected, engine_errors = (
                        _validate_excel_write_item(
                            engine_results[prepared["_manifest_write_idx"]],
                            baseline_item,
                            prepared["baseline_path"],
                            prepared["temp_out"],
                            prepared["plan_obj"],
                            result,
                            prepared["accepted_existing_errors"],
                            engine_proc.returncode,
                        )
                    )
                    if (
                        baseline_index is not None
                        and isinstance(baseline_item, dict)
                        and baseline_item.get("writtenCells") == 0
                        and isinstance(baseline_item.get("errorCount"), int)
                        and prepared["baseline_path"].is_file()
                    ):
                        verified_baseline_cache[_template_identity(prepared)] = (
                            baseline_item,
                            prepared["baseline_path"],
                        )
                    prepared.update(
                        baseline_errors=baseline_errors,
                        expected=expected,
                        engine_errors=engine_errors,
                    )
                    if not prepared["verify"]:
                        results[prepared["index"]] = _finalize_no_verify_job(
                            prepared
                        )
                    else:
                        pending_verify.append(prepared)
                except _FillError as exc:
                    result["failures"].append(
                        {"type": exc.failure_type, "message": exc.message}
                    )
                    results[prepared["index"]] = _finish_expense_result(
                        result,
                        prepared["require_tie"],
                        prepared["started"],
                        False,
                        exc.exit_code,
                    )
                except Exception as exc:
                    result["failures"].append(
                        {
                            "type": "excel_expense_unexpected_error",
                            "message": (
                                f"{type(exc).__name__}: "
                                f"{_sanitize_text(exc)}"
                            ),
                        }
                    )
                    results[prepared["index"]] = _finish_expense_result(
                        result,
                        prepared["require_tie"],
                        prepared["started"],
                        False,
                        2,
                    )

        # Stage 3: bind each independent audit to its staged workbook before publishing.
        verify_batch_calls = verify_groups(pending_verify, batch_root, results, run_process)

    final_results: list[dict[str, Any]] = []
    for index in range(total):
        result = results[index]
        if result is None:
            started = _timestamp()
            base = _init_expense_result(None, None, None, None)
            result = _fail_job(
                base,
                "excel_expense_unexpected_error",
                f"jobs[{index}] 未产生结果。",
                require_tie=require_tie,
                started=started,
            )
        final_results.append(result)
    passed_count = sum(1 for result in final_results if result.get("passed"))
    failed_count = total - passed_count
    passed = failed_count == 0 and total > 0
    exit_code = 0 if passed else (
        1
        if any(result.get("exitCode") == 1 for result in final_results)
        else 2
    )
    return {
        "command": "fill-batch",
        "passed": passed,
        "exitCode": exit_code,
        "total": total,
        "passedCount": passed_count,
        "failedCount": failed_count,
        "patchBatchCalls": patch_batch_calls,
        "excelBatchCalls": excel_batch_calls,
        "verifyBatchCalls": verify_batch_calls,
        "expenseAdapterCalls": expense_adapter_calls,
        "expenseJournalCacheHits": expense_journal_cache_hits,
        "baselineRecalcsSaved": baseline_recalcs_saved,
        "results": final_results,
        "failures": [],
        "elapsedMs": int((time.perf_counter() - batch_started) * 1000),
    }


def _resolve_manifest_item_paths(
    item: Mapping[str, Any], base_dir: Path
) -> dict[str, Any]:
    resolved = dict(item)
    for key in _PATH_FIELDS:
        value = resolved.get(key)
        if not isinstance(value, str) or not value.strip():
            continue
        path = Path(value).expanduser()
        if not path.is_absolute():
            path = (base_dir / path).resolve()
        else:
            path = path.resolve()
        resolved[key] = str(path)
    return resolved


def fill_excel_batch_from_args(args: Any) -> dict[str, Any]:
    """Read a batch manifest, resolve relative paths and run the batch."""

    started = _timestamp()
    try:
        manifest_path = Path(args.manifest).expanduser().resolve()
    except Exception as exc:
        return _batch_failure(
            "excel_batch_manifest_invalid",
            f"无法解析 manifest 路径：{exc}",
            started=started,
        )
    if not manifest_path.is_file():
        return _batch_failure(
            "excel_batch_manifest_missing",
            f"manifest 文件不存在：{manifest_path}",
            started=started,
        )
    try:
        with manifest_path.open("r", encoding="utf-8-sig") as handle:
            raw = json.load(handle)
    except Exception as exc:
        return _batch_failure(
            "excel_batch_manifest_invalid",
            f"无法读取 batch manifest：{exc}",
            started=started,
        )
    if isinstance(raw, Mapping):
        raw_jobs = raw.get("jobs")
        if not isinstance(raw_jobs, list):
            return _batch_failure(
                "excel_batch_manifest_invalid",
                "manifest 顶层对象必须包含数组 jobs。",
                started=started,
            )
        if any(key in raw and not isinstance(raw[key], bool)
               for key in ("excelDaemon", "excel_daemon")):
            return _batch_failure(
                "excel_batch_manifest_invalid", "excelDaemon 必须是布尔值。", started=started,
            )
        manifest_excel_daemon = bool(_pick(raw, "excelDaemon", "excel_daemon"))
    elif isinstance(raw, list):
        raw_jobs = raw
        manifest_excel_daemon = False
    else:
        return _batch_failure(
            "excel_batch_manifest_invalid",
            "manifest 顶层必须是对象或数组。",
            started=started,
        )
    jobs: list[Any] = []
    for item in raw_jobs:
        if isinstance(item, Mapping):
            jobs.append(
                _resolve_manifest_item_paths(item, manifest_path.parent)
            )
        else:
            jobs.append(item)
    excel_chunk_size = getattr(args, "excel_chunk_size", None)
    if excel_chunk_size is None:
        excel_chunk_size = 25
    return fill_excel_batch(
        jobs,
        dry_run=bool(getattr(args, "dry_run", False)),
        overwrite=bool(getattr(args, "overwrite", False)),
        verify=not bool(getattr(args, "no_verify", False)),
        require_tie=bool(getattr(args, "require_tie", False)),
        verifier=getattr(args, "verifier", None),
        expense_home=getattr(args, "expense_home", None),
        node=getattr(args, "node", None),
        allow_expense_warnings=bool(
            getattr(args, "allow_expense_warnings", False)
        ),
        cache_dir=getattr(args, "cache_dir", None),
        excel_chunk_size=excel_chunk_size,
        excel_daemon=bool(
            getattr(args, "excel_daemon", False) or manifest_excel_daemon
        ),
    )
