"""R15 只读项目预检与路线分流规划器。

本模块只做一件事：对每份登记模板做**单次**只读预检（``subjects.describe``），
复用 ``preflight-signoff`` 的既有错格签认分析，把每份模板路由到 5 条互斥路线
之一，并给出下一步计划。

它绝不写任何文件、不创建目录、不启动 Excel / COM，也不放宽任何审核门禁：

* ``direct_fill``：验收已 ``full-passed``，或已是受控修复副本且已无剩余签认/人工项；
* ``repair_quotes_then_fill``：原模板仅有已证实弯引号类 ``#NAME?``，修完弯引号后
  可零签认直接填写（仅 ``repair-quotes`` 口径）；
* ``repair_quotes_and_signoff_then_fill``：原模板同时有纯弯引号格与仍需
  ``_xll.*`` 签认的格，修完弯引号后再按剩余签认项填写（仅 ``repair-quotes`` 口径）；
* ``signoff_then_fill``：可直接按 ``preflight-signoff`` 的精确签认清单填写；
* ``manual_review_required``：其余全部情况（真实/潜在断链、运行期公式错误、
  未知根因、完整交付拦截、识别失败等），不得自动放行。
"""

from __future__ import annotations

import copy
import json
import os
import time
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

from . import preflight_signoff, subjects
from .errors import _FillError

COMMAND = "triage"
SUPPORTED_SUFFIXES = (".xlsx", ".xlsm")
POLICY_CHOICES = ("strict", "repair-quotes")
ROUTE_KEYS = (
    "direct_fill",
    "repair_quotes_then_fill",
    "repair_quotes_and_signoff_then_fill",
    "signoff_then_fill",
    "manual_review_required",
)
REPAIR_ROUTE_KEYS = (
    "repair_quotes_then_fill",
    "repair_quotes_and_signoff_then_fill",
)


def _empty_route_counts() -> dict[str, int]:
    return {route: 0 for route in ROUTE_KEYS}


def _empty_capabilities() -> dict[str, Any]:
    return {
        "balance": False,
        "journal": False,
        "fields": False,
        "tocFields": [],
        "tableCount": 0,
    }


def _empty_summary() -> dict[str, int]:
    return {
        "blankErrorCount": 0,
        "curlyQuoteCount": 0,
        "recommendedSignoffCount": 0,
        "resolvedByQuoteRepairCount": 0,
        "manualReviewCount": 0,
    }


def _argument_failure(
    failure_type: str, message: str, *, policy: Any = "strict"
) -> dict[str, Any]:
    return {
        "command": COMMAND,
        "policy": policy,
        "passed": False,
        "exitCode": 2,
        "total": 0,
        "passedCount": 0,
        "failedCount": 0,
        "routeCounts": _empty_route_counts(),
        "results": [],
        "failures": [{"type": failure_type, "message": message}],
        "elapsedMs": 0,
    }


def _entry_failure(
    template: str, failure_type: str, message: str
) -> dict[str, Any]:
    return {
        "template": template,
        "templateId": None,
        "code": None,
        "name": None,
        "status": None,
        "passed": False,
        "exitCode": 2,
        "route": "manual_review_required",
        "quoteRepairedCopy": False,
        "blankErrorCount": 0,
        "curlyQuoteCount": 0,
        "recommendedSignoff": [],
        "acceptedExistingErrors": [],
        "manualReviewRequired": [],
        "resolvedByQuoteRepair": [],
        "canClearWithSignoffOnly": False,
        "verifySnippet": None,
        "inputCapabilities": _empty_capabilities(),
        "summary": _empty_summary(),
        "failures": [{"type": failure_type, "message": message}],
    }


def _as_list(value: Any) -> list:
    return list(value) if isinstance(value, (list, tuple)) else []


def _reasons(item: Any) -> list[str]:
    if not isinstance(item, Mapping):
        return []
    reasons = item.get("reasons")
    if isinstance(reasons, (list, tuple)):
        return [str(reason) for reason in reasons]
    return []


def _is_pure_curly(item: Any) -> bool:
    return _reasons(item) == ["curly_quote"]


def _accepted_errors(items: Any) -> list[dict[str, Any]]:
    accepted: list[dict[str, Any]] = []
    for item in _as_list(items):
        if not isinstance(item, Mapping):
            continue
        accepted.append(
            {
                "location": item.get("location"),
                "errorValue": item.get("errorValue"),
            }
        )
    return accepted


def _curly_quote_count(described: Mapping[str, Any]) -> int:
    try:
        curly, _direct, _upstream, _latent, _actual = (
            preflight_signoff._collect_root_causes(described)
        )
    except Exception:
        return 0
    return len(curly)


def _input_capabilities(described: Mapping[str, Any]) -> dict[str, Any]:
    """Derive input capabilities from the already-loaded describe() payload."""

    tables = described.get("tables")
    if not isinstance(tables, Mapping):
        tables = {}
    toc = described.get("toc")
    if not isinstance(toc, Mapping):
        toc = {}

    balance = False
    journal = False
    for table in tables.values():
        if not isinstance(table, Mapping):
            continue
        if not journal and table.get("journal"):
            journal = True
        if not balance:
            ranges = table.get("ranges")
            if isinstance(ranges, (list, tuple)):
                for entry in ranges:
                    if not isinstance(entry, (list, tuple)) or len(entry) < 4:
                        continue
                    if entry[3]:
                        balance = True
                        break

    return {
        "balance": balance,
        "journal": journal,
        "fields": bool(tables),
        "tocFields": sorted(str(key) for key in toc.keys()),
        "tableCount": len(tables),
    }


def _select_route(policy: str, base: Mapping[str, Any]) -> str:
    status = base.get("status")
    repaired = base.get("quoteRepairedCopy") is True
    recommended = _as_list(base.get("recommendedSignoff"))
    resolved = _as_list(base.get("resolvedByQuoteRepair"))
    manual = _as_list(base.get("manualReviewRequired"))
    can_clear = base.get("canClearWithSignoffOnly") is True

    if status == "full-passed" or (
        repaired and bool(resolved) and not recommended and not manual
    ):
        return "direct_fill"

    if policy == "repair-quotes" and not repaired and not manual and can_clear:
        pure = [item for item in recommended if _is_pure_curly(item)]
        others = [item for item in recommended if not _is_pure_curly(item)]
        if pure and not others:
            return "repair_quotes_then_fill"
        if pure and others:
            return "repair_quotes_and_signoff_then_fill"
        return "signoff_then_fill"

    if can_clear:
        return "signoff_then_fill"
    return "manual_review_required"


def _repair_next_steps(route: str) -> list[str]:
    if route == "repair_quotes_then_fill":
        return [
            "1. repair-quotes 生成受控副本（使用本结果的 repairManifest 或 --template/--out-dir）",
            "2. 对修复副本执行 fill / fill-batch（修复后无需签认）",
        ]
    return [
        "1. repair-quotes 生成受控副本（使用本结果的 repairManifest 或 --template/--out-dir）",
        "2. 对副本跑 preflight-signoff 核实 SHA-256 与实际签认项",
        "3. 把核实后的 verifySnippet 合并进 profile，再执行 fill / fill-batch",
    ]


def _build_entry(
    display: str,
    described: Mapping[str, Any],
    base: Mapping[str, Any],
    policy: str,
) -> dict[str, Any]:
    recommended = _as_list(base.get("recommendedSignoff"))
    resolved = _as_list(base.get("resolvedByQuoteRepair"))
    manual = _as_list(base.get("manualReviewRequired"))
    accepted = _as_list(base.get("acceptedExistingErrors"))
    repaired = base.get("quoteRepairedCopy") is True
    curly_count = _curly_quote_count(described)

    route = _select_route(policy, base)

    if route == "signoff_then_fill":
        snippet = base.get("verifySnippet")
        if isinstance(snippet, Mapping):
            verify_snippet: Any = copy.deepcopy(dict(snippet))
        else:
            verify_snippet = {
                "allowExistingPlaceholders": True,
                "acceptedExistingErrors": copy.deepcopy(_accepted_errors(accepted)),
            }
    elif route == "repair_quotes_and_signoff_then_fill":
        projected = _accepted_errors(
            [item for item in recommended if not _is_pure_curly(item)]
        )
        verify_snippet = {
            "allowExistingPlaceholders": True,
            "acceptedExistingErrors": projected,
        }
    elif route in ("direct_fill", "repair_quotes_then_fill"):
        verify_snippet = {
            "allowExistingPlaceholders": True,
            "acceptedExistingErrors": [],
        }
    else:
        verify_snippet = None

    entry: dict[str, Any] = {
        "template": display,
        "templateId": base.get("templateId"),
        "code": base.get("code"),
        "name": base.get("name"),
        "status": base.get("status"),
        "passed": True,
        "exitCode": 0,
        "route": route,
        "quoteRepairedCopy": repaired,
        "blankErrorCount": int(base.get("blankErrorCount") or 0),
        "curlyQuoteCount": curly_count,
        "recommendedSignoff": copy.deepcopy(recommended),
        "acceptedExistingErrors": copy.deepcopy(accepted),
        "manualReviewRequired": copy.deepcopy(manual),
        "resolvedByQuoteRepair": copy.deepcopy(resolved),
        "canClearWithSignoffOnly": base.get("canClearWithSignoffOnly") is True,
        "verifySnippet": verify_snippet,
        "inputCapabilities": _input_capabilities(described),
        "summary": {
            "blankErrorCount": int(base.get("blankErrorCount") or 0),
            "curlyQuoteCount": curly_count,
            "recommendedSignoffCount": len(recommended),
            "resolvedByQuoteRepairCount": len(resolved),
            "manualReviewCount": len(manual),
        },
        "safetyNote": base.get("safetyNote"),
        "failures": [],
    }

    if route == "repair_quotes_and_signoff_then_fill":
        entry["projectedAfterRepairQuotes"] = True
        entry["projectedVerifySnippet"] = copy.deepcopy(verify_snippet)
        entry["nextSteps"] = _repair_next_steps(route)
    elif route == "repair_quotes_then_fill":
        entry["projectedAfterRepairQuotes"] = True
        entry["nextSteps"] = _repair_next_steps(route)

    if (
        route == "manual_review_required"
        and policy == "repair-quotes"
        and not repaired
        and curly_count > 0
    ):
        entry["repairQuotesHelpful"] = True

    return entry


def _process_template(template: Any, policy: str) -> dict[str, Any]:
    try:
        path = Path(template).expanduser()
    except (TypeError, ValueError) as exc:
        return _entry_failure(
            str(template), "template_invalid", f"模板路径无效：{exc}"
        )
    display = str(path)
    try:
        exists = path.exists()
        is_file = path.is_file()
    except OSError as exc:
        return _entry_failure(
            display, "template_invalid", f"无法访问模板路径：{exc}"
        )
    if not exists:
        return _entry_failure(
            display, "template_not_found", f"模板文件不存在：{display}"
        )
    if not is_file:
        return _entry_failure(
            display, "template_invalid", f"模板路径不是文件：{display}"
        )
    suffix = path.suffix.lower()
    if suffix not in SUPPORTED_SUFFIXES:
        return _entry_failure(
            display,
            "unsupported_template",
            f"不支持的模板类型：{suffix or '无扩展名'}；仅支持 .xlsx / .xlsm 只读预检。",
        )

    # Exactly one describe() call per template; never read the workbook again.
    try:
        described = subjects.describe(str(path))
    except _FillError as exc:
        return _entry_failure(display, exc.failure_type, exc.message)
    except Exception as exc:
        return _entry_failure(
            display,
            "triage_preflight_failed",
            f"只读预检失败：{type(exc).__name__}: {exc}",
        )
    if not isinstance(described, Mapping):
        return _entry_failure(
            display,
            "triage_preflight_failed",
            "只读预检返回结构无效：期望对象。",
        )

    try:
        base = preflight_signoff._build_result(path, described)
    except Exception as exc:
        return _entry_failure(
            display,
            "triage_preflight_failed",
            f"签认建议分析失败：{type(exc).__name__}: {exc}",
        )
    if not isinstance(base, Mapping):
        return _entry_failure(
            display,
            "triage_preflight_failed",
            "签认建议分析返回结构无效：期望对象。",
        )
    try:
        return _build_entry(display, described, base, policy)
    except Exception as exc:
        return _entry_failure(
            display,
            "triage_preflight_failed",
            f"路线分流失败：{type(exc).__name__}: {exc}",
        )


def _build_repair_manifest(
    entries: Sequence[Mapping[str, Any]], repaired_out_dir: Any
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    templates = [str(entry.get("template")) for entry in entries]
    if repaired_out_dir is None or str(repaired_out_dir).strip() == "":
        return {"templates": templates}, []

    try:
        out_dir = Path(str(repaired_out_dir)).expanduser()
    except Exception:
        out_dir = Path(str(repaired_out_dir))

    jobs: list[dict[str, str]] = []
    by_out: dict[str, list[tuple[str, str]]] = {}
    for entry in entries:
        template = str(entry.get("template"))
        out = out_dir / Path(template).name
        jobs.append({"template": template, "out": str(out)})
        by_out.setdefault(os.path.normcase(str(out)), []).append(
            (template, str(out))
        )

    warnings: list[dict[str, Any]] = []
    for colliding in by_out.values():
        if len(colliding) < 2:
            continue
        out = colliding[0][1]
        warnings.append(
            {
                "type": "repair_manifest_name_collision",
                "out": out,
                "templates": [template for template, _out in colliding],
                "message": (
                    f"输出文件同名碰撞：{len(colliding)} 份模板都会写入 {out}；"
                    "请先调整 --repaired-out-dir 或拆分批次，未自动覆盖。"
                ),
            }
        )
    return {"jobs": jobs}, warnings


def triage_templates(
    templates: Sequence[str | Path],
    *,
    policy: str = "strict",
    repaired_out_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Read-only triage and route planning over a non-empty template sequence."""

    started = time.perf_counter()

    if policy not in POLICY_CHOICES:
        payload = _argument_failure(
            "triage_policy_invalid",
            f"不支持的 policy：{policy!r}；仅支持 strict 或 repair-quotes。",
            policy=policy,
        )
        payload["elapsedMs"] = int((time.perf_counter() - started) * 1000)
        return payload

    if (
        templates is None
        or isinstance(templates, (str, bytes, bytearray))
        or not isinstance(templates, Sequence)
        or len(templates) == 0
    ):
        payload = _argument_failure(
            "triage_empty", "templates 必须是非空模板路径数组。", policy=policy
        )
        payload["elapsedMs"] = int((time.perf_counter() - started) * 1000)
        return payload

    results: list[dict[str, Any]] = []
    for template in templates:
        try:
            item = _process_template(template, policy)
        except Exception as exc:  # isolate every template's failure
            item = _entry_failure(
                str(template),
                "triage_template_failed",
                f"只读预检失败：{type(exc).__name__}: {exc}",
            )
        results.append(item)

    total = len(results)
    passed_count = sum(1 for item in results if item.get("passed") is True)
    failed_count = total - passed_count
    route_counts = _empty_route_counts()
    for item in results:
        route = item.get("route")
        if route in route_counts:
            route_counts[route] += 1
        else:
            route_counts["manual_review_required"] += 1
    passed = failed_count == 0 and total > 0

    payload: dict[str, Any] = {
        "command": COMMAND,
        "policy": policy,
        "passed": passed,
        "exitCode": 0 if passed else 2,
        "total": total,
        "passedCount": passed_count,
        "failedCount": failed_count,
        "routeCounts": route_counts,
        "results": results,
        "failures": [],
    }

    repair_entries = [
        item
        for item in results
        if item.get("passed") is True and item.get("route") in REPAIR_ROUTE_KEYS
    ]
    if policy == "repair-quotes" and repair_entries:
        manifest, warnings = _build_repair_manifest(
            repair_entries, repaired_out_dir
        )
        payload["repairManifest"] = manifest
        payload["repairManifestWarnings"] = warnings

    payload["elapsedMs"] = int((time.perf_counter() - started) * 1000)
    return payload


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


def _load_triage_manifest(
    manifest: Any,
) -> tuple[list[str] | None, str | None, str | None]:
    """Return ``(templates, failure_type, message)`` for the 3 manifest shapes."""

    try:
        manifest_path = Path(str(manifest)).expanduser().resolve()
    except Exception as exc:
        return None, "triage_manifest_invalid", f"无法解析 manifest 路径：{exc}"
    if not manifest_path.is_file():
        return (
            None,
            "triage_manifest_missing",
            f"manifest 文件不存在：{manifest_path}",
        )
    try:
        with manifest_path.open("r", encoding="utf-8-sig") as handle:
            raw = json.load(handle)
    except Exception as exc:
        return None, "triage_manifest_invalid", f"无法读取 triage manifest：{exc}"

    if isinstance(raw, Mapping):
        if "templates" in raw:
            raw_entries = raw.get("templates")
        elif "jobs" in raw:
            raw_entries = raw.get("jobs")
        else:
            return (
                None,
                "triage_manifest_invalid",
                "manifest 顶层对象必须包含 templates 或 jobs 数组。",
            )
        if not isinstance(raw_entries, list):
            return (
                None,
                "triage_manifest_invalid",
                "manifest 的 templates / jobs 必须是数组。",
            )
    elif isinstance(raw, list):
        raw_entries = raw
    else:
        return (
            None,
            "triage_manifest_invalid",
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
            return (
                None,
                "triage_manifest_invalid",
                f"manifest 第 {index + 1} 项缺少有效的 template 路径。",
            )
        try:
            path = Path(text).expanduser()
            if not path.is_absolute():
                path = base_dir / path
            resolved = path.resolve()
        except Exception as exc:
            return (
                None,
                "triage_manifest_invalid",
                f"manifest 第 {index + 1} 项 template 路径无效：{exc}",
            )
        templates.append(str(resolved))
    return templates, None, None


def _scan_directory(directory: Any) -> list[Path] | None:
    try:
        root = Path(str(directory)).expanduser()
    except Exception:
        return None
    try:
        if not root.exists() or not root.is_dir():
            return None
        files = [
            path
            for path in root.rglob("*")
            if path.is_file()
            and path.suffix.lower() in SUPPORTED_SUFFIXES
            and not path.name.startswith("~$")
        ]
    except OSError:
        return None
    files.sort(key=lambda path: os.path.normcase(str(path)))
    return files


def triage_from_args(args: Any) -> dict[str, Any]:
    """Adapter for an argparse.Namespace (or mapping) with template/dir/manifest."""

    started = time.perf_counter()
    if isinstance(args, Mapping):
        get = lambda key: args.get(key)
    else:
        get = lambda key: getattr(args, key, None)

    raw_templates = get("template")
    raw_dir = get("dir")
    raw_manifest = get("manifest")
    policy = get("policy")
    if policy is None:
        policy = "strict"
    repaired_out_dir = get("repaired_out_dir")
    if repaired_out_dir is not None and str(repaired_out_dir).strip() == "":
        repaired_out_dir = None

    def finish(payload: dict[str, Any]) -> dict[str, Any]:
        payload["elapsedMs"] = int((time.perf_counter() - started) * 1000)
        return payload

    if policy not in POLICY_CHOICES:
        return finish(
            _argument_failure(
                "triage_policy_invalid",
                f"不支持的 policy：{policy!r}；仅支持 strict 或 repair-quotes。",
                policy=policy,
            )
        )

    template_values = _normalize_template_arg(raw_templates)
    has_dir = raw_dir is not None and str(raw_dir).strip() != ""
    has_manifest = raw_manifest is not None and str(raw_manifest).strip() != ""
    if not template_values and not has_dir and not has_manifest:
        return finish(
            _argument_failure(
                "triage_input_missing",
                "缺少输入：请至少提供 --template、--dir 或 --manifest 之一。",
                policy=policy,
            )
        )

    collected: list[Any] = list(template_values)

    if has_dir:
        files = _scan_directory(raw_dir)
        if files is None:
            return finish(
                _argument_failure(
                    "triage_dir_missing",
                    f"--dir 不存在或不是目录：{raw_dir}",
                    policy=policy,
                )
            )
        collected.extend(files)

    if has_manifest:
        manifest_templates, failure_type, message = _load_triage_manifest(
            raw_manifest
        )
        if failure_type is not None:
            return finish(
                _argument_failure(failure_type, message or "", policy=policy)
            )
        assert manifest_templates is not None
        collected.extend(manifest_templates)

    # Merge template -> dir -> manifest, dedupe by canonical path, keep order.
    templates: list[Any] = []
    seen: set[str] = set()
    for item in collected:
        try:
            path = Path(item).expanduser().resolve()
        except Exception:
            key = os.path.normcase(str(item))
            if key in seen:
                continue
            seen.add(key)
            templates.append(item)
            continue
        key = os.path.normcase(str(path))
        if key in seen:
            continue
        seen.add(key)
        templates.append(str(path))

    return triage_templates(
        templates, policy=policy, repaired_out_dir=repaired_out_dir
    )
