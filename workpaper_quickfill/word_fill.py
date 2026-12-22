"""Word fast-fill branch.

The replacement engine is the vendored, MIT-licensed
Lee2277-t/word-batch-generator (`vendor/word_batch_generator`, commit
b7565be, v1.0.0). This module uses its bundled core or an external CLI, runs an inspect gate
before writing, defaults to visible Excel rows only, then runs the
independent post-fill checks in docx_scan.py.
"""

from __future__ import annotations

import importlib.util
import json
import os
import re
import shutil
import sys
import tempfile
import time
from pathlib import Path
from typing import Any, Sequence

from .docx_scan import verify_word_outputs
from .runner import parse_year_args, publish_staged_file, run_process


ENGINE_ENV_KEYS = (
    "WORKPAPER_WORD_ENGINE",
    "WORD_BATCH_GENERATOR_CLI",
    "WORD_BATCH_GENERATOR_HOME",
)
MERGED_PRINT_FILENAME = "全部合并打印版.docx"
_WEAK_ANCHOR_RE = re.compile(r"^[\d\s.,%+\-()+:/￥$]+$")
_CORE_CACHE: dict[str, Any] = {}
_BUNDLED = Path(__file__).resolve().parent.parent / "vendor" / "word_batch_generator" / "cli.py"


def _normalize_engine_path(value: str | Path) -> Path | None:
    path = Path(value).expanduser()
    if path.is_dir():
        candidate = path / "cli.py"
        if candidate.is_file():
            return candidate.resolve()
        for exe in sorted(path.glob("*.exe")):
            return exe.resolve()
        return None
    if path.is_file():
        return path.resolve()
    return None


def resolve_word_engine(explicit: str | Path | None = None) -> Path | None:
    """Find the word-batch-generator CLI, preferring the vendored copy."""

    if explicit:
        return _normalize_engine_path(explicit)
    for key in ENGINE_ENV_KEYS:
        value = os.environ.get(key, "").strip()
        if value:
            found = _normalize_engine_path(value)
            if found is not None:
                return found
    here = Path(__file__).resolve().parent.parent
    candidates = [
        here / "vendor" / "word_batch_generator" / "cli.py",
        here / "vendor" / "word-batch-generator" / "cli.py",
    ]
    for candidate in candidates:
        found = _normalize_engine_path(candidate)
        if found is not None:
            return found
    cwd = Path.cwd()
    for base in (here, cwd, cwd.parent, here.parent):
        for rel in (
            ("word-batch-generator", "cli.py"),
            ("vendor", "word-batch-generator", "cli.py"),
            ("word-batch-generator", "Word模板批量生成工具.exe"),
        ):
            found = _normalize_engine_path(base.joinpath(*rel))
            if found is not None:
                return found
    return None


def engine_command(engine_path: Path) -> list[str]:
    if engine_path.suffix.lower() == ".py":
        return [sys.executable, "-B", str(engine_path)]
    return [str(engine_path)]


def _add_opt(cmd: list[str], flag: str, value: Any) -> None:
    if value is not None and str(value) != "":
        cmd.extend([flag, str(value)])


def _parse_bool(value: Any, default: bool = False) -> bool:
    if value is None:
        return default
    if isinstance(value, str):
        return value.strip().lower() in {"1", "true", "yes", "y"}
    return bool(value)


def _load_core(engine: Path) -> Any | None:
    """Load the matching upstream core module for read-only row grouping."""

    here = Path(__file__).resolve().parent.parent
    candidates = []
    if engine.suffix.lower() == ".py":
        candidates.append(engine.parent / "core.py")
    candidates.append(here / "vendor" / "word_batch_generator" / "core.py")
    core_path = next((p for p in candidates if p.is_file()), None)
    if core_path is None:
        return None
    key = str(core_path.resolve())
    if key in _CORE_CACHE:
        return _CORE_CACHE[key]
    try:
        spec = importlib.util.spec_from_file_location(
            "workpaper_quickfill_vendor_core", key
        )
        if spec is None or spec.loader is None:
            return None
        module = importlib.util.module_from_spec(spec)
        # dataclasses in the vendored core resolves string annotations via
        # sys.modules[cls.__module__], so register before executing.
        sys.modules[spec.name] = module
        spec.loader.exec_module(module)
        _CORE_CACHE[key] = module
        return module
    except Exception:
        return None


def _selection_summary(dataset: Any, options: dict[str, Any]) -> tuple[dict, list]:
    """Calculate the expected groups independently of the generation report."""
    rows = list(dataset.rows)
    skip_hidden = _parse_bool(options.get("skip_hidden_rows"), False)
    selected = [row for row in rows if not (skip_hidden and row.hidden)]
    merge_cols = [
        str(col) for col in (options.get("merge_group_columns") or []) if str(col)
    ]
    groups: list[list[Any]] = []
    if merge_cols:
        buckets: dict[tuple[str, ...], list[Any]] = {}
        for row in selected:
            key = tuple(row.display_values.get(col, "") for col in merge_cols)
            if all(str(part) == "" for part in key):
                groups.append([row])
                continue
            bucket = buckets.get(key)
            if bucket is None:
                bucket = []
                buckets[key] = bucket
                groups.append(bucket)
            bucket.append(row)
    else:
        groups = [[row] for row in selected]
    return {
        "rowsTotal": len(rows),
        "rowsVisible": sum(1 for row in rows if not row.hidden),
        "rowsHidden": sum(1 for row in rows if row.hidden),
        "rowsSelected": len(selected),
        "groups": len(groups),
        "visibleOnly": skip_hidden,
        "sheet": dataset.active_sheet,
    }, groups


def _check_word_sources(core, dataset, groups, effective, supplied):
    options = effective["options"]
    columns = list(options.get("merge_group_columns") or [])
    if options.get("group_by_column"):
        columns.append(options["group_by_column"])
    rules = [item for item in effective["mappings"] + effective["text_rules"]
             if item.get("enabled", True) and item.get("column")]
    columns.extend(item["column"] for item in rules)
    if any(column not in dataset.headers for column in columns):
        raise ValueError("替换或分组使用的列在源表中不存在。")
    if not groups:
        raise ValueError("没有选中的源数据行。")
    anchors = [item["find_text"] for item in rules if "find_text" in item]
    if len(set(anchors)) != len(anchors):
        raise ValueError("启用的文本替换规则含重复锚点，无法确定填入哪一列。")
    for rule in (supplied.get("mappings") or []) + (supplied.get("text_rules") or []):
        if type(rule.get("enabled", True)) is not bool or rule.get("fmt", "text") not in core.FORMAT_OPTIONS:
            raise ValueError("请核对 Word 配置的 enabled 布尔值和 fmt 格式名称。")
    slots = {item["slot_id"]: item for item in effective["mappings"]}
    for old in supplied.get("mappings", []):
        if not old.get("enabled", True):
            continue
        new = slots.get(old.get("slot_id"))
        if not new or any(old.get(k) and old[k] != new.get(k)
                          for k in ("original_text", "part_name", "location", "column")):
            raise ValueError("模板高亮槽位或映射已变化，请重新核对 profile。")
    for group in groups:
        for row in group:
            for rule in rules:
                value = row.values.get(rule["column"])
                fmt = rule.get("fmt")
                invalid = value is None or not str(value).strip()
                if invalid and fmt == "text_or_wu":
                    continue
                if fmt in ("number_2", "number_plain_2", "integer", "rmb_upper"):
                    invalid = not re.fullmatch(
                        r"[¥￥]?[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?", str(value).strip()
                    )
                if fmt in ("date_cn", "date_iso"):
                    invalid = core._parse_date_value(value) is None
                if invalid or str(value).strip().upper() in {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#NULL!", "#NUM!", "#N/A"}:
                    raise ValueError(f"源表第 {row.row_number} 行的 {rule['column']} 为空、报错或格式不符。")


def _word_expectation(core, rules, group):
    """Keep expected text in memory only. Ordinary text profiles allow full comparison."""
    def rendered(rule, row):
        value = core.format_value(row.values[rule.column], rule.fmt)
        return f"{rule.prefix}{value}{rule.suffix}"

    if len(group) == 1 and all(hasattr(rule, "find_text") for rule in rules):
        return {rule.find_text: rendered(rule, group[0]) for rule in rules}
    return {rendered(rule, row) for row in group for rule in rules}


def _read_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8-sig") as handle:
        data = json.load(handle)
    if not isinstance(data, dict):
        raise ValueError("profile 顶层必须是 JSON 对象")
    return data


def _word_command(engine, template, data, output, profile, sheet, header_row, *, inspect=None):
    cmd = engine_command(engine) + ["-t", str(template), "-e", str(data), "-o", str(output)]
    if inspect is not None:
        cmd.extend(["--inspect", "--save-profile", str(inspect)])
    if profile is not None:
        cmd.extend(["--profile", str(profile)])
    _add_opt(cmd, "--sheet", sheet)
    cmd.extend(["--header-row", str(header_row)])
    return cmd


def _inspect_args(
    *,
    engine: Path,
    template: Path,
    data: Path,
    target_dir: Path,
    effective_profile: Path,
    profile: Path | None,
    sheet: str | None,
    header_row: int,
    mode: str | None,
    sample_row: int | None,
    rules: Sequence[str],
    filename_pattern: str | None,
    group_by: str | None,
    merge_by: Sequence[str],
    merge_print: bool,
    export_pdf: bool,
    export_ledger: bool,
    include_hidden: bool,
) -> list[str]:
    cmd = _word_command(engine, template, data, target_dir, profile, sheet, header_row,
                        inspect=effective_profile)
    _add_opt(cmd, "--mode", mode)
    if sample_row is not None:
        cmd.extend(["--sample-row", str(sample_row)])
    for rule in rules:
        cmd.extend(["--rule", rule])
    _add_opt(cmd, "--filename-pattern", filename_pattern)
    _add_opt(cmd, "--group-by", group_by)
    merge_values = [str(item).strip() for item in merge_by if str(item).strip()]
    if merge_values:
        cmd.extend(["--merge-by", ",".join(merge_values)])
    if merge_print:
        cmd.append("--merge-print")
    if export_pdf:
        cmd.append("--export-pdf")
    if export_ledger:
        cmd.append("--export-ledger")
    if not include_hidden:
        cmd.append("--skip-hidden")
    return cmd


def _gate_profile(
    effective: dict[str, Any],
    *,
    profile_supplied: bool,
    explicit_manual: bool,
    allow_unmapped: bool,
    allow_weak_anchors: bool,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, Any]]:
    """Validate effective mappings after inspect, before writing any file."""

    failures: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    options = effective.get("options") or {}
    mappings = list(effective.get("mappings") or [])
    text_rules = list(effective.get("text_rules") or [])
    detect_mode = str(options.get("detect_mode") or "")
    enabled_mappings = [
        item
        for item in mappings
        if item.get("enabled", True) and str(item.get("column") or "").strip()
    ]
    disabled_mappings = [item for item in mappings if item not in enabled_mappings]
    enabled_rules = [
        item
        for item in text_rules
        if item.get("enabled", True) and str(item.get("column") or "").strip()
    ]
    disabled_rules = [item for item in text_rules if item not in enabled_rules]

    if not enabled_mappings and not enabled_rules:
        failures.append(
            {
                "type": "word_no_effective_rules",
                "message": "有效替换规则为 0；已拒绝生成。请检查 --profile、清单列名或使用 --save-profile 查看映射。",
            }
        )
    zero_match_rules = [
        item
        for item in enabled_rules
        if int(item.get("match_count") or 0) <= 0
    ]
    if zero_match_rules:
        failures.append(
            {
                "type": "word_rule_no_match",
                "message": f"{len(zero_match_rules)} 条已启用替换规则在模板中命中 0 次，已拒绝生成。",
            }
        )
    if (disabled_mappings or disabled_rules) and not allow_unmapped:
        failures.append(
            {
                "type": "word_unmapped_fields",
                "message": (
                    f"存在未启用/未映射的字段（高亮槽位 {len(disabled_mappings)} 个，"
                    f"文本规则 {len(disabled_rules)} 条）；如已确认可传 --allow-unmapped。"
                ),
            }
        )
    # A sample reverse-inference rule based on a short/numeric anchor is how
    # the upstream tool can "succeed" while corrupting unrelated numbers.
    if (
        detect_mode == "sample"
        and not profile_supplied
        and not explicit_manual
        and not allow_weak_anchors
    ):
        weak = []
        for item in enabled_rules:
            text = str(item.get("find_text") or "").strip()
            if len(text) < 2 or _WEAK_ANCHOR_RE.fullmatch(text):
                weak.append(text)
        if weak:
            failures.append(
                {
                    "type": "word_weak_sample_anchors",
                    "message": (
                        f"样本反推含短/纯数值锚点（{len(weak)} 条），默认拒绝；"
                        "请提供审定 profile，或显式传 --allow-weak-anchors。"
                    ),
                }
            )
    total_hits = sum(int(item.get("match_count") or 0) for item in enabled_rules)
    summary = {
        "mode": detect_mode,
        "mappings": len(mappings),
        "enabledMappings": len(enabled_mappings),
        "textRules": len(text_rules),
        "enabledTextRules": len(enabled_rules),
        "disabledMappings": len(disabled_mappings),
        "disabledTextRules": len(disabled_rules),
        "totalHits": total_hits,
    }
    return failures, warnings, summary


def fill_word(
    *,
    template: str | Path,
    data: str | Path,
    out_dir: str | Path,
    profile: str | Path | None = None,
    accept_detected: bool = False,
    word_engine: str | Path | None = None,
    sheet: str | None = None,
    header_row: int | None = None,
    mode: str | None = None,
    sample_row: int | None = None,
    rules: Sequence[str] = (),
    filename_pattern: str | None = None,
    group_by: str | None = None,
    merge_by: Sequence[str] = (),
    merge_print: bool = False,
    export_pdf: bool = False,
    export_ledger: bool = False,
    include_hidden: bool = False,
    allow_unmapped: bool = False,
    allow_weak_anchors: bool = False,
    overwrite: bool = False,
    dry_run: bool = False,
    save_profile: str | Path | None = None,
    verify: bool = True,
    stale_years: Sequence[int] = (),
    forbidden_terms: Sequence[str] = (),
    placeholder_patterns: Sequence[str] | None = None,
    allow_unchanged: bool = False,
    expected_count: int | None = None,
) -> dict[str, Any]:
    """Fill a .docx template from an Excel list, then verify generated files.

    Visible Excel rows are used by default (``include_hidden=False``). A Word
    fill must be backed by an explicit profile, ``--accept-detected``, or
    explicit manual ``--rule`` arguments.
    """

    started = time.perf_counter()
    template_path = Path(template).expanduser().resolve()
    data_path = Path(data).expanduser().resolve()
    target_dir = Path(out_dir).expanduser().resolve()
    profile_path = Path(profile).expanduser().resolve() if profile else None
    save_profile_path = (
        Path(save_profile).expanduser().resolve() if save_profile else None
    )
    engine = resolve_word_engine(word_engine)
    result: dict[str, Any] = {
        "command": "fill",
        "kind": "word",
        "passed": False,
        "exitCode": 1,
        "template": str(template_path),
        "data": str(data_path),
        "outputDir": str(target_dir),
        "profile": str(profile_path) if profile_path else None,
        "engine": {"name": "word-batch-generator"},
        "fill": {"attempted": False},
        "inspection": None,
        "verification": None,
        "failures": [],
        "warnings": [],
    }

    def finish(
        *, passed: bool, exit_code: int | None = None
    ) -> dict[str, Any]:
        result["passed"] = bool(passed)
        result["exitCode"] = int(
            exit_code if exit_code is not None else (0 if passed else 1)
        )
        result["elapsedMs"] = int((time.perf_counter() - started) * 1000)
        return result

    def fail(
        message: str,
        failure_type: str,
        *,
        exit_code: int = 1,
        **extra: Any,
    ) -> dict[str, Any]:
        failure = {"type": failure_type, "message": message}
        failure.update(extra)
        result["failures"].append(failure)
        return finish(passed=False, exit_code=exit_code)

    if not template_path.is_file():
        return fail(f"Word 模板不存在：{template_path}", "word_template_missing", exit_code=2)
    if template_path.suffix.lower() != ".docx":
        return fail(
            "Word 快速填写第一版只支持 .docx 模板；.doc 请先用 Word 另存为 .docx。",
            "word_template_unsupported",
            exit_code=2,
        )
    if not data_path.is_file():
        return fail(f"清单 Excel 不存在：{data_path}", "word_data_missing", exit_code=2)
    if profile_path is not None and not profile_path.is_file():
        return fail(
            f"Word profile 不存在：{profile_path}", "word_profile_missing", exit_code=2
        )
    if engine is None:
        return fail(
            "找不到 word-batch-generator 引擎（本应使用 vendor/word_batch_generator/cli.py）。"
            "请传 --word-engine 指向其 cli.py/EXE，或设置 WORKPAPER_WORD_ENGINE。",
            "word_engine_missing",
            exit_code=2,
        )
    explicit_manual = (
        not profile_path and mode == "manual" and bool(list(rules))
    )
    if not (profile_path or accept_detected or explicit_manual):
        return fail(
            "为避免自动识别静默漏填，Word 填写必须提供审定 --profile，"
            "或显式传 --accept-detected，或使用 --mode manual 并提供 --rule。",
            "word_profile_required",
            exit_code=2,
        )
    if target_dir.exists() and not target_dir.is_dir():
        return fail(f"Word 输出位置必须是目录：{target_dir}", "word_output_not_dir", exit_code=2)

    # Resolve effective sheet/header row before inspect. The upstream tool
    # loads Excel before it applies profile options, so these two values must
    # come from the profile's options when the caller did not pass them.
    if save_profile_path in (template_path, data_path):
        return fail("保存配置不能覆盖模板或清单。", "word_profile_conflict", exit_code=2)
    supplied_profile = {}
    desired_sheet = sheet
    desired_header = header_row
    if profile_path is not None:
        try:
            supplied_profile = _read_json(profile_path)
        except Exception as exc:
            return fail(
                f"无法读取 Word profile：{exc}", "word_profile_invalid", exit_code=2
            )
        profile_options = supplied_profile.get("options") or {}
        if not isinstance(profile_options, dict) or not isinstance(profile_options.get("merge_group_columns", []), list):
            return fail("Word profile.options 必须是对象，merge_group_columns 必须是数组。", "word_profile_invalid", exit_code=2)
        if desired_sheet is None:
            desired_sheet = profile_options.get("sheet_name") or None
        if desired_header is None:
            desired_header = profile_options.get("header_row", 1)
    if desired_header is None:
        desired_header = 1
    if type(desired_header) is not int or desired_header < 1:
        return fail("--header-row 必须 >= 1。", "word_header_row_invalid", exit_code=2)
    core = _load_core(engine)
    bundled = engine == _BUNDLED
    if core is None:
        return fail("无法加载清单读取模块。", "word_selection_unavailable", exit_code=2)
    try:
        dataset = core.load_excel_data(str(data_path), sheet_name=desired_sheet, header_row=int(desired_header))
        resolved_sheet = dataset.active_sheet
        if desired_sheet and resolved_sheet != desired_sheet:
            raise ValueError("清单中找不到指定的工作表。")
    except Exception as exc:
        return fail(str(exc), "word_sheet_invalid", exit_code=2)

    result["engine"]["path"] = str(engine)
    with tempfile.TemporaryDirectory(prefix="quickfill-word-") as tmp:
        temp_root = Path(tmp)
        effective_path = temp_root / "effective-profile.json"
        inspect_cmd = _inspect_args(
            engine=engine,
            template=template_path,
            data=data_path,
            target_dir=target_dir,
            effective_profile=effective_path,
            profile=profile_path,
            sheet=resolved_sheet,
            header_row=int(desired_header),
            mode=mode,
            sample_row=sample_row,
            rules=rules,
            filename_pattern=filename_pattern,
            group_by=group_by,
            merge_by=merge_by,
            merge_print=merge_print,
            export_pdf=export_pdf,
            export_ledger=export_ledger,
            include_hidden=include_hidden,
        )
        result["inspection"] = {
            "attempted": True,
            "command": inspect_cmd,
            "effectiveProfileSaved": bool(save_profile_path),
        }
        if bundled and profile_path and not rules:
            try:
                profile_obj = core.load_profile(str(profile_path))
                mappings = core.apply_profile_to_slots(
                    core.scan_docx_highlights(str(template_path)), profile_obj["mappings"], dataset.headers
                )
                text_rules = core.apply_profile_to_text_rules(
                    profile_obj["text_rules"], dataset.headers, docx_path=str(template_path)
                )
                options = profile_obj["options"]
                merge_cols = [col.strip() for raw in merge_by for col in re.split("[,，]", raw) if col.strip()]
                options.update(
                    sheet_name=resolved_sheet, header_row=int(desired_header),
                    filename_pattern=filename_pattern or options.get("filename_pattern")
                    or core.suggest_filename_pattern(dataset, mappings, text_rules),
                    group_by_column=group_by or options.get("group_by_column", ""),
                    merge_group_columns=merge_cols or options.get("merge_group_columns") or [],
                    remove_highlights=True, skip_hidden_rows=not include_hidden,
                    export_merged_print_docx=bool(merge_print or options.get("export_merged_print_docx")),
                    export_pdf=bool(export_pdf or options.get("export_pdf")),
                    export_ledger=bool(export_ledger or options.get("export_ledger")),
                )
                core.save_profile(str(effective_path), mappings, options=options, text_rules=text_rules)
                result["engine"]["inspectionMode"] = "bundled-core"
            except Exception as exc:
                return fail(f"Word 配置检查失败：{exc}", "word_inspect_failed", exit_code=2)
        else:
            try:
                inspect_proc = run_process(inspect_cmd)
            except Exception as exc:
                return fail(f"Word inspect 调用失败：{exc}", "word_inspect_exception", exit_code=2)
            result["engine"]["inspectExitCode"] = inspect_proc.returncode
            result["engine"]["inspectStdoutTail"] = inspect_proc.stdout[-4000:]
            result["engine"]["inspectStderrTail"] = inspect_proc.stderr[-4000:]
            if inspect_proc.returncode != 0:
                return fail("Word inspect 失败，请查看 engine.inspectStderrTail。", "word_inspect_failed", exit_code=2)
        if not effective_path.is_file():
            return fail(
                "Word inspect 未产出有效 profile，无法生成。",
                "word_inspect_no_profile",
                exit_code=2,
            )
        try:
            effective = _read_json(effective_path)
        except Exception as exc:
            return fail(
                f"无法读取 inspect 有效 profile：{exc}",
                "word_inspect_profile_invalid",
                exit_code=2,
            )
        # Bind visible-only selection explicitly in the effective profile so
        # inspect and generation can never disagree about hidden rows.
        effective.setdefault("options", {})
        effective["options"]["skip_hidden_rows"] = not include_hidden
        effective_path.write_text(
            json.dumps(effective, ensure_ascii=False, indent=2), encoding="utf-8"
        )

        gate_failures, gate_warnings, rule_summary = _gate_profile(
            effective,
            profile_supplied=profile_path is not None,
            explicit_manual=explicit_manual,
            allow_unmapped=allow_unmapped,
            allow_weak_anchors=allow_weak_anchors,
        )
        result["warnings"].extend(gate_warnings)
        selection, groups = _selection_summary(dataset, effective["options"])
        if expected_count is not None and int(expected_count) != len(groups):
            gate_failures.append({"type": "word_expected_count_mismatch",
                                  "message": f"指定 {expected_count} 份，清单实际分组 {len(groups)} 份。"})
        if not gate_failures:
            try:
                _check_word_sources(core, dataset, groups, effective, supplied_profile)
            except ValueError as exc:
                gate_failures.append({"type": "word_source_invalid", "message": str(exc)})
        inspection = {
            "mode": rule_summary["mode"],
            "mappings": rule_summary["mappings"],
            "enabledMappings": rule_summary["enabledMappings"],
            "textRules": rule_summary["textRules"],
            "enabledTextRules": rule_summary["enabledTextRules"],
            "disabledMappings": rule_summary["disabledMappings"],
            "disabledTextRules": rule_summary["disabledTextRules"],
            "totalHits": rule_summary["totalHits"],
            "selection": selection,
        }
        result["inspection"].update(inspection)

        if save_profile_path is not None:
            try:
                save_profile_path.parent.mkdir(parents=True, exist_ok=True)
                if save_profile_path == profile_path and gate_failures:
                    raise ValueError("预检失败，未覆盖已有 profile。")
                shutil.copyfile(effective_path, save_profile_path)
                result["inspection"]["savedProfile"] = str(save_profile_path)
                result["savedProfile"] = str(save_profile_path)
            except Exception as exc:
                result["warnings"].append(
                    {
                        "type": "word_save_profile_failed",
                        "message": f"保存有效 profile 失败：{exc}",
                    }
                )
        if gate_failures:
            for item in gate_failures:
                result["failures"].append(item)
            return finish(passed=False, exit_code=2)
        result["inspection"]["passed"] = True

        if dry_run:
            result["dryRun"] = True
            result["engine"]["command"] = inspect_cmd
            return finish(passed=True, exit_code=0)

        target_dir.mkdir(parents=True, exist_ok=True)
        staging = Path(tempfile.mkdtemp(prefix=".quickfill-", dir=str(target_dir)))
        try:
            generation_cmd = _word_command(
                engine, template_path, data_path, staging, effective_path, resolved_sheet, int(desired_header)
            )
            result["engine"]["command"] = generation_cmd
            result["fill"]["attempted"] = True
            expected_text = {}
            try:
                if bundled:
                    result["engine"]["generationMode"] = "bundled-core"
                    cfg = core.load_profile(str(effective_path))
                    options = cfg["options"]
                    config = core.GenerationConfig(
                        template_path=str(template_path), excel_path=str(data_path),
                        output_dir=str(staging), mappings=cfg["mappings"], text_rules=cfg["text_rules"],
                        **{key: options[key] for key in (
                            "sheet_name", "header_row", "filename_pattern", "group_by_column",
                            "merge_group_columns", "skip_hidden_rows", "remove_highlights",
                            "export_merged_print_docx", "export_pdf", "export_ledger",
                        ) if key in options},
                    )
                    summary = core.batch_generate(config)
                    if summary.failed or len(summary.items) != len(groups):
                        return fail("生成失败或输出组数与预检不符。", "word_engine_failed")
                    if config.export_pdf and summary.pdf_succeeded != len(groups):
                        return fail("PDF 导出数量与主文档不一致。", "word_pdf_incomplete")
                    active = [r for r in config.mappings + config.text_rules if r.enabled and r.column]
                    hits = rule_summary["enabledMappings"] + rule_summary["totalHits"]
                    for item, group in zip(summary.items, groups):
                        if item.row_numbers != [r.row_number for r in group]:
                            return fail("合并明细行与清单不一致。", "word_group_mismatch")
                        if item.replaced_slots < hits + len(group) - 1 or (len(group) == 1 and item.replaced_slots != hits):
                            return fail(f"清单第 {item.row_number} 行替换数与预检不一致。", "word_hit_mismatch")
                        if verify:
                            expected_text[Path(item.output_path)] = _word_expectation(core, active, group)
                    result["engine"]["exitCode"] = 0
                else:
                    proc = run_process(generation_cmd)
                    result["engine"].update(exitCode=proc.returncode, stdoutTail=proc.stdout[-4000:],
                                            stderrTail=proc.stderr[-4000:])
                    if proc.returncode != 0:
                        return fail(f"Word 引擎退出码为 {proc.returncode}。", "word_engine_failed")
            except Exception as exc:
                return fail(f"Word 生成调用失败：{exc}", "word_fill_exception")

            generated = sorted(path for path in staging.rglob("*") if path.is_file())
            result["fill"]["generatedFiles"] = [
                str(path.relative_to(staging)) for path in generated
            ]
            if not generated:
                return fail(
                    "word-batch-generator 没有生成任何文件。",
                    "word_no_generated_files",
                    exit_code=1,
                )

            # Check all destination collisions before moving anything.
            destinations: list[tuple[Path, Path]] = []
            for source in generated:
                rel = source.relative_to(staging)
                destination = target_dir / rel
                if destination.resolve() in (template_path, data_path, profile_path, save_profile_path):
                    return fail("生成文件与输入文件同名，拒绝覆盖。", "word_output_conflict", exit_code=2)
                if destination.is_dir():
                    return fail("生成文件与现有目录冲突。", "word_output_conflict", exit_code=2)
                if destination.exists() and not overwrite:
                    return fail(
                        f"目标文件已存在：{destination}。传 --overwrite 允许覆盖。",
                        "word_output_exists",
                        exit_code=2,
                    )
                destinations.append((source, destination))
            helper = staging / MERGED_PRINT_FILENAME
            main_docx = [p for p in generated if p.suffix.lower() == ".docx" and p != helper]
            result["fill"].update(
                succeeded=False, docxCount=len(main_docx), expectedCount=len(groups),
                pdfCount=sum(p.suffix.lower() == ".pdf" for p in generated),
            )
            if len(main_docx) != len(groups):
                return fail("生成主文档数量与源数据分组不一致。", "word_output_count_mismatch")
            if verify:
                verification = verify_word_outputs(
                    template_path,
                    main_docx,
                    stale_years=stale_years,
                    placeholder_patterns=(
                        tuple(placeholder_patterns)
                        if placeholder_patterns is not None
                        else (r"\{\{[^{}\r\n]{1,200}\}\}",)
                    ),
                    forbidden_terms=forbidden_terms,
                    expected_count=len(groups),
                    expected_text=expected_text,
                    allow_unchanged=allow_unchanged,
                )
                for entry in verification["files"]:
                    entry["path"] = str(target_dir / Path(entry["path"]).relative_to(staging))
                for entry in verification["failures"]:
                    if entry.get("file"):
                        entry["file"] = str(target_dir / Path(entry["file"]).relative_to(staging))
                result["verification"] = verification
                result["failures"].extend(verification.get("failures", []))
                result["warnings"].extend(verification.get("warnings", []))
                if not verification["passed"]:
                    return finish(passed=False, exit_code=1)

            try:
                for source, destination in destinations:
                    destination.parent.mkdir(parents=True, exist_ok=True)
                    publish_staged_file(source, destination, overwrite)
            except OSError as exc:
                return fail(f"安装已审核文件失败：{exc}", "word_delivery_failed")
            result["fill"].update(
                succeeded=True, files=[str(dest) for _, dest in destinations],
                helperFiles=[str(dest) for src, dest in destinations if src == helper],
            )
            return finish(passed=True, exit_code=0)
        finally:
            shutil.rmtree(staging, ignore_errors=True)


def fill_word_from_args(args: Any) -> dict[str, Any]:
    """Adapter for cli.py to keep this module testable without argparse."""

    stale_years = parse_year_args(getattr(args, "stale_year", None))
    result = fill_word(
        template=args.template,
        data=args.data,
        out_dir=args.out,
        profile=args.profile,
        accept_detected=bool(getattr(args, "accept_detected", False)),
        word_engine=getattr(args, "word_engine", None),
        sheet=getattr(args, "sheet", None),
        header_row=getattr(args, "header_row", None),
        mode=getattr(args, "mode", None),
        sample_row=getattr(args, "sample_row", None),
        rules=getattr(args, "rule", None) or (),
        filename_pattern=getattr(args, "filename_pattern", None),
        group_by=getattr(args, "group_by", None),
        merge_by=getattr(args, "merge_by", None) or (),
        merge_print=bool(getattr(args, "merge_print", False)),
        export_pdf=bool(getattr(args, "export_pdf", False)),
        export_ledger=bool(getattr(args, "export_ledger", False)),
        include_hidden=bool(getattr(args, "include_hidden", False)),
        allow_unmapped=bool(getattr(args, "allow_unmapped", False)),
        allow_weak_anchors=bool(getattr(args, "allow_weak_anchors", False)),
        overwrite=bool(getattr(args, "overwrite", False)),
        dry_run=bool(getattr(args, "dry_run", False)),
        save_profile=getattr(args, "save_profile", None),
        verify=not bool(getattr(args, "no_verify", False)),
        stale_years=stale_years,
        forbidden_terms=getattr(args, "forbid_text", None) or (),
        allow_unchanged=bool(getattr(args, "allow_unchanged", False)),
        expected_count=getattr(args, "expected_count", None),
    )
    return result
