"""Excel fast-fill branch (first slice: a "cells" profile).

The profile is a small JSON DSL:

* ``fixed`` writes constants or source cells into named template cells;
* ``rows`` writes mapped source columns into an existing *blank* target row
  range. It never inserts rows.
* ``verify`` supplies optional defaults for the independent
  workpaper-verifier post-fill gate.

The template is inspected read-only with openpyxl. Actual writes are done by
the external xlsx_fast.py patch command, which preserves formulas, styles,
merges and VBA; values are never written with openpyxl. The output is first
written to a temporary file and moved into place only after the engine
succeeds.
"""

from __future__ import annotations

import json
import re
import sys
import tempfile
import time
from datetime import date, datetime, time as datetime_time
from decimal import Decimal
from pathlib import Path
from typing import Any, Sequence

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from .excel_common import (
    _FillError, _convert_fixed_value, _discover_tools, _effective_verify_config,
    _excel_options, _fail, _install_checked_workbook, _is_blank, _missing_audit_checks,
    _date_value, _number_value, _parse_cell, _parse_json_output, _parse_source_ref, _read_cells,
    _same_path, _text_value, _validate_verify_flags, _values_equal, _verification_command,
)
from .excel_daemon import is_daemon_enabled
from .subjects import _is_amount_title
from .runner import run_process


_MISSING = object()
_COL_RE = re.compile(r"^[A-Za-z]{1,3}$")


def _require_int(value: Any, label: str, minimum: int = 1) -> int:
    if isinstance(value, bool) or not isinstance(value, int):
        _fail("excel_profile_invalid", f"{label} 必须是整数。")
    if value < minimum:
        _fail("excel_profile_invalid", f"{label} 必须 >= {minimum}。")
    return value


def _parse_column(ref: Any, label: str) -> int:
    if not isinstance(ref, str) or not _COL_RE.fullmatch(ref.strip()):
        _fail("excel_profile_invalid", f"{label} 必须是单列字母（如 B、AA）。")
    try:
        return column_index_from_string(ref.strip().upper())
    except Exception:
        _fail("excel_profile_invalid", f"{label} 必须是单列字母（如 B、AA）。")


def _read_json_dict(path: Path, failure_type: str) -> dict[str, Any]:
    try:
        with path.open("r", encoding="utf-8-sig") as handle:
            data = json.load(handle)
    except Exception as exc:
        _fail(failure_type, f"无法读取 JSON：{exc}")
    if not isinstance(data, dict):
        _fail(failure_type, "JSON 顶层必须是对象。")
    return data


def _build_merged_lookup(ws: Any) -> tuple[dict[tuple[int, int], str], list[tuple[int, int, int, int, str]]]:
    cell_map: dict[tuple[int, int], str] = {}
    large_ranges: list[tuple[int, int, int, int, str]] = []
    for merged in ws.merged_cells.ranges:
        label = str(merged)
        span = (merged.max_row - merged.min_row + 1) * (merged.max_col - merged.min_col + 1)
        if span <= 2048:
            for r in range(merged.min_row, merged.max_row + 1):
                for c in range(merged.min_col, merged.max_col + 1):
                    cell_map.setdefault((r, c), label)
        else:
            large_ranges.append((merged.min_row, merged.max_row, merged.min_col, merged.max_col, label))
    return cell_map, large_ranges


def _merged_range(
    ws: Any,
    row: int,
    col: int,
    *,
    lookup: tuple[dict[tuple[int, int], str], list[tuple[int, int, int, int, str]]] | None = None,
) -> str | None:
    if lookup is not None:
        cell_map, large_ranges = lookup
        hit = cell_map.get((row, col))
        if hit is not None:
            return hit
        for min_r, max_r, min_c, max_c, label in large_ranges:
            if min_r <= row <= max_r and min_c <= col <= max_c:
                return label
        return None
    for merged in ws.merged_cells.ranges:
        if (
            merged.min_row <= row <= merged.max_row
            and merged.min_col <= col <= merged.max_col
        ):
            return str(merged)
    return None


def _is_formula(cell: Any) -> bool:
    value = cell.value
    return getattr(cell, "data_type", None) == "f" or (
        isinstance(value, str) and value.startswith("=")
    )


def _ensure_blank_target(
    ws: Any,
    row: int,
    col: int,
    *,
    sheet: str,
    merged_lookup: tuple[dict[tuple[int, int], str], list[tuple[int, int, int, int, str]]] | None = None,
) -> None:
    cell = ws.cell(row=row, column=col)
    coord = f"{get_column_letter(col)}{row}"
    merged = _merged_range(ws, row, col, lookup=merged_lookup)
    if merged is not None:
        _fail(
            "excel_target_merged",
            f"目标格 {sheet}!{coord} 位于合并区域 {merged}；默认拒绝写入。",
        )
    if _is_formula(cell):
        _fail(
            "excel_target_formula",
            f"目标格 {sheet}!{coord} 是公式格；默认拒绝写入，避免破坏公式。",
        )
    if not _is_blank(cell.value):
        _fail(
            "excel_target_not_empty",
            f"目标格 {sheet}!{coord} 已有内容；默认拒绝覆盖。",
        )


def _is_zero(value: Any) -> bool:
    if isinstance(value, str):
        return bool(re.fullmatch(r"[¥￥]?[+-]?(?:0+|0{1,3}(?:,000)+)(?:\.0+)?", value.strip()))
    return not isinstance(value, bool) and value == 0


def _convert_row_value(
    value: Any, value_type: str, label: str
) -> tuple[Any, bool] | None:
    if _is_blank(value):
        return None
    if value_type == "date":
        return _date_value(value, label), False
    if value_type == "text":
        return _text_value(value, label), True
    if value_type in ("number", "amount"):
        return _number_value(value, label), False
    # auto: preserve Excel strings as text (leading zeros!), convert only
    # unambiguous scalar types.
    if isinstance(value, bool):
        return value, False
    if isinstance(value, (int, float, Decimal)):
        return _number_value(value, label), False
    if isinstance(value, (datetime, date, datetime_time)):
        return _text_value(value, label), True
    if isinstance(value, str):
        return value, True
    _fail("excel_source_value_invalid", f"{label} 的类型不受支持。")
    return None


def _source_header_columns(
    ws: Any,
    header_row: int,
    semantic_columns: dict[str, Any],
    *,
    sheet_label: str,
) -> dict[str, int]:
    try:
        row_values = next(
            ws.iter_rows(
                min_row=header_row, max_row=header_row, values_only=True
            ),
            (),
        )
    except Exception:
        row_values = ()
    headers: dict[str, list[int]] = {}
    for index, value in enumerate(row_values, start=1):
        if _is_blank(value):
            continue
        text = str(value).strip()
        if text:
            headers.setdefault(text, []).append(index)
    missing: list[str] = []
    duplicate: list[str] = []
    resolved: dict[str, int] = {}
    for key, header_name in semantic_columns.items():
        name = str(header_name).strip()
        matches = headers.get(name, [])
        if not matches:
            missing.append(name)
        elif len(matches) > 1:
            duplicate.append(name)
        else:
            resolved[key] = matches[0]
    if missing:
        _fail(
            "excel_source_header_missing",
            f"源表 {sheet_label} 第 {header_row} 行缺少表头：{', '.join(missing)}。",
        )
    if duplicate:
        _fail(
            "excel_source_header_duplicate",
            f"源表 {sheet_label} 第 {header_row} 行表头重复：{', '.join(duplicate)}。",
        )
    return resolved


def _load_profile(path: Path) -> dict[str, Any]:
    profile = _read_json_dict(path, "excel_profile_invalid")
    if profile.get("kind") != "cells":
        _fail(
            "excel_profile_kind_unsupported",
            "首版 Excel 快速填写只支持 kind=\"cells\" 的 profile。",
        )
    fixed = profile.get("fixed", [])
    rows = profile.get("rows", [])
    if fixed is None:
        fixed = []
    if rows is None:
        rows = []
    if not isinstance(fixed, list) or not isinstance(rows, list):
        _fail("excel_profile_invalid", "profile.fixed 与 profile.rows 必须是数组。")
    if not fixed and not rows:
        _fail("excel_no_rules", "profile 中没有 fixed 或 rows，已拒绝空填写。")
    source = profile.get("source", {})
    if source is None:
        source = {}
    if not isinstance(source, dict):
        _fail("excel_profile_invalid", "profile.source 必须是对象。")
    verify_cfg = profile.get("verify", {})
    if verify_cfg is None:
        verify_cfg = {}
    if not isinstance(verify_cfg, dict):
        _fail("excel_profile_invalid", "profile.verify 必须是对象。")
    if "requireTie" in verify_cfg:
        _fail(
            "require_tie_unsupported",
            "--require-tie 仅支持 kind=subject/expense 的 Excel profile；cells profile 没有对应的 tie 评估。",
        )
    _validate_verify_flags(verify_cfg)
    return profile


def _plan_cells(
    *,
    template_path: Path,
    data_path: Path,
    profile: dict[str, Any],
    profile_dir: Path,
) -> dict[str, Any]:
    source_path = data_path
    try:
        source_wb = load_workbook(source_path, read_only=True, data_only=True)
    except Exception as exc:
        _fail("excel_data_invalid", f"无法读取源数据工作簿：{exc}")
    try:
        template_wb = load_workbook(template_path, data_only=False)
    except Exception as exc:
        source_wb.close()
        _fail("excel_template_invalid", f"无法读取 Excel 模板：{exc}")

    try:
        merged_cache: dict[str, tuple[dict[tuple[int, int], str], list[tuple[int, int, int, int, str]]]] = {}
        source_cfg = profile.get("source") or {}
        default_header_row = _require_int(
            source_cfg.get("headerRow", 1), "source.headerRow", 1
        )
        default_source_sheet = source_cfg.get("sheet")
        if default_source_sheet is None:
            default_source_sheet = source_wb.active.title
        else:
            default_source_sheet = str(default_source_sheet)
            if default_source_sheet not in source_wb.sheetnames:
                _fail(
                    "excel_source_sheet_missing",
                    f"源数据工作表 {default_source_sheet!r} 不存在。",
                )

        ops: dict[str, list[dict[str, Any]]] = {}
        planned_targets: dict[tuple[str, int, int], Any] = {}
        sheet_counts: dict[str, int] = {}

        skipped = set()

        def add_op(
            sheet_name: str,
            row: int,
            col: int,
            value: Any,
            text_flag: bool,
            date_flag: bool = False,
            skip: bool = False,
        ) -> None:
            coord = f"{get_column_letter(col)}{row}"
            key = (sheet_name, row, col)
            if key in planned_targets or key in skipped:
                _fail(
                    "excel_duplicate_target",
                    f"profile 重复写入目标格 {sheet_name}!{coord}。",
                )
            if skip:
                skipped.add(key)
                return
            op: dict[str, Any] = {"cell": coord, "value": value}
            if text_flag:
                op["text"] = True
            if date_flag:
                op["date"] = True
            ops.setdefault(sheet_name, []).append(op)
            planned_targets[key] = (
                {"value": value, "date": True} if date_flag else value
            )
            sheet_counts[sheet_name] = sheet_counts.get(sheet_name, 0) + 1

        refs = {
            i: _parse_source_ref(source_wb, default_source_sheet, rule["source"], f"fixed[{i}]")
            for i, rule in enumerate(profile.get("fixed") or [])
            if isinstance(rule, dict) and "source" in rule
        }
        headers = {i: (sheet, default_header_row, col) for i, (sheet, row, col) in refs.items()
                   if row > default_header_row}
        fixed_cells = _read_cells(source_wb, [*refs.values(), *headers.values()])
        # Fixed cells -----------------------------------------------------
        for index, rule in enumerate(profile.get("fixed") or []):
            label = f"fixed[{index}]"
            if not isinstance(rule, dict):
                _fail("excel_profile_invalid", f"{label} 必须是对象。")
            sheet_name = rule.get("sheet")
            if not isinstance(sheet_name, str) or not sheet_name:
                _fail("excel_profile_invalid", f"{label}.sheet 必填。")
            if sheet_name not in template_wb.sheetnames:
                _fail(
                    "excel_target_sheet_missing",
                    f"目标工作表 {sheet_name!r} 不存在。",
                )
            target_ws = template_wb[sheet_name]
            row, col = _parse_cell(rule.get("cell"), f"{label}.cell")
            coord = f"{get_column_letter(col)}{row}"
            has_value = "value" in rule
            has_source = "source" in rule
            if has_value == has_source:
                _fail(
                    "excel_profile_invalid",
                    f"{label} 必须且只能提供 value 或 source 之一。",
                )
            if has_source:
                cell = fixed_cells.get(refs[index])
                if cell is not None and cell.data_type == "e":
                    _fail("excel_source_value_invalid", f"{label} 引用的源单元格为 Excel 错误。")
                value = cell.value if cell is not None else None
                from_source = True
            else:
                value = rule.get("value")
                from_source = False
            value_type = rule.get("type", "auto")
            if value_type not in {"auto", "text", "number", "amount", "date"}:
                _fail(
                    "excel_profile_invalid",
                    f"{label}.type 只支持 auto/text/number/amount/date。",
                )
            declared_text = rule.get("text")
            if declared_text is not None and not isinstance(declared_text, bool):
                _fail("excel_profile_invalid", f"{label}.text 必须是布尔值。")
            if value_type == "date":
                if declared_text is True:
                    _fail(
                        "excel_profile_invalid",
                        f"{label}.text 不能与 type=date 同时使用。",
                    )
                text_argument = False
            elif value_type == "text":
                if declared_text is False:
                    _fail(
                        "excel_profile_invalid",
                        f"{label}.text 与 type=text 冲突。",
                    )
                text_argument = True
            elif value_type in ("number", "amount"):
                if declared_text is True:
                    _fail(
                        "excel_profile_invalid",
                        f"{label}.text 与 type={value_type} 冲突。",
                    )
                text_argument = False
            else:
                text_argument = declared_text
            converted = _convert_fixed_value(
                value,
                text_flag=text_argument,
                label=label,
                from_source=from_source,
                value_type="number" if value_type == "amount" else value_type,
            )
            if converted is None:
                continue
            op_value, text_flag = converted

            skip = False
            if value_type not in ("date", "text") and not declared_text and _is_zero(op_value):
                title = getattr(fixed_cells.get(headers.get(index)), "value", None)
                if not title and row > 1:
                    title = target_ws.cell(1, col).value
                if not title and col > 1:
                    title = target_ws.cell(row, col - 1).value
                skip = value_type == "amount" or _is_amount_title(title)

            # previous, if supplied, is the expected current value.
            if "previous" in rule:
                previous = rule.get("previous")
                current = target_ws.cell(row=row, column=col).value
                if _is_formula(target_ws.cell(row=row, column=col)):
                    _fail(
                        "excel_target_formula",
                        f"目标格 {sheet_name}!{coord} 是公式格；默认拒绝写入。",
                    )
                merged_lookup = merged_cache.get(sheet_name)
                if merged_lookup is None:
                    merged_lookup = _build_merged_lookup(target_ws)
                    merged_cache[sheet_name] = merged_lookup
                merged = _merged_range(target_ws, row, col, lookup=merged_lookup)
                if merged is not None:
                    _fail(
                        "excel_target_merged",
                        f"目标格 {sheet_name}!{coord} 位于合并区域 {merged}；默认拒绝写入。",
                    )
                if skip and not _is_blank(current):
                    _fail(
                        "excel_target_not_empty",
                        f"目标格 {sheet_name}!{coord} 已有内容，跳过零金额会保留旧值，请先核实模板。",
                    )
                if not _values_equal(current, previous):
                    _fail(
                        "excel_previous_mismatch",
                        f"目标格 {sheet_name}!{coord} 当前值与 profile.previous 不符；已拒绝写入。",
                    )
            else:
                merged_lookup = merged_cache.get(sheet_name)
                if merged_lookup is None:
                    merged_lookup = _build_merged_lookup(target_ws)
                    merged_cache[sheet_name] = merged_lookup
                _ensure_blank_target(
                    target_ws, row, col, sheet=sheet_name, merged_lookup=merged_lookup
                )
            add_op(
                sheet_name,
                row,
                col,
                op_value,
                text_flag,
                date_flag=value_type == "date",
                skip=skip,
            )

        # Rows ------------------------------------------------------------
        for index, rule in enumerate(profile.get("rows") or []):
            label = f"rows[{index}]"
            if not isinstance(rule, dict):
                _fail("excel_profile_invalid", f"{label} 必须是对象。")
            sheet_name = rule.get("sheet")
            if not isinstance(sheet_name, str) or not sheet_name:
                _fail("excel_profile_invalid", f"{label}.sheet 必填。")
            if sheet_name not in template_wb.sheetnames:
                _fail(
                    "excel_target_sheet_missing",
                    f"目标工作表 {sheet_name!r} 不存在。",
                )
            target_ws = template_wb[sheet_name]
            first_data_row = _require_int(
                rule.get("firstDataRow"), f"{label}.firstDataRow", 1
            )
            last_data_row = rule.get("lastDataRow", _MISSING)
            stop_label = rule.get("stopLabel", _MISSING)
            if last_data_row is not _MISSING and stop_label is not _MISSING:
                _fail(
                    "excel_profile_invalid",
                    f"{label} 只能指定 lastDataRow 或 stopLabel 之一。",
                )
            if last_data_row is not _MISSING:
                last_data_row = _require_int(
                    last_data_row, f"{label}.lastDataRow", first_data_row
                )
            if stop_label is not _MISSING:
                if "keyColumn" not in rule:
                    _fail(
                        "excel_profile_invalid",
                        f"{label}.stopLabel 需要同时提供 keyColumn。",
                    )
                stop_key_col = _parse_column(
                    rule.get("keyColumn"), f"{label}.keyColumn"
                )
            else:
                stop_key_col = None

            source_rule = rule.get("source") or {}
            if not isinstance(source_rule, dict):
                _fail("excel_profile_invalid", f"{label}.source 必须是对象。")
            source_sheet = source_rule.get("sheet", default_source_sheet)
            if not isinstance(source_sheet, str):
                _fail("excel_profile_invalid", f"{label}.source.sheet 必须是字符串。")
            if source_sheet not in source_wb.sheetnames:
                _fail(
                    "excel_source_sheet_missing",
                    f"{label} 的源工作表 {source_sheet!r} 不存在。",
                )
            header_row = _require_int(
                source_rule.get("headerRow", default_header_row),
                f"{label}.source.headerRow",
                1,
            )
            semantic_columns = rule.get("columns")
            if not isinstance(semantic_columns, dict) or not semantic_columns:
                _fail(
                    "excel_profile_invalid",
                    f"{label}.columns 必须是非空对象（语义键 -> 源表头）。",
                )
            mapping = rule.get("map")
            if not isinstance(mapping, list) or not mapping:
                _fail("excel_profile_invalid", f"{label}.map 必须是非空数组。")
            map_specs: list[tuple[str, int, str, bool]] = []
            for map_index, item in enumerate(mapping):
                if not isinstance(item, dict):
                    _fail(
                        "excel_profile_invalid",
                        f"{label}.map[{map_index}] 必须是对象。",
                    )
                source_key = item.get("from")
                if not isinstance(source_key, str) or source_key not in semantic_columns:
                    _fail(
                        "excel_profile_invalid",
                        f"{label}.map[{map_index}].from 必须引用 columns 中存在的语义键。",
                    )
                target_col = _parse_column(
                    item.get("target"), f"{label}.map[{map_index}].target"
                )
                value_type = item.get("type", "auto")
                if value_type not in {"auto", "text", "number", "amount", "date"}:
                    _fail(
                        "excel_profile_invalid",
                        f"{label}.map[{map_index}].type 只支持 auto/text/number/amount/date。",
                    )
                is_money = value_type == "amount" or (
                    value_type in ("auto", "number") and _is_amount_title(semantic_columns[source_key])
                )
                map_specs.append((source_key, target_col, value_type, is_money))

            # Resolve source headers and rows.
            resolved_headers = _source_header_columns(
                source_wb[source_sheet],
                header_row,
                semantic_columns,
                sheet_label=source_sheet,
            )
            source_rows: list[tuple[int, dict[str, Any]]] = []
            possible_formulas = []
            for source_row_number, row_values in enumerate(
                source_wb[source_sheet].iter_rows(
                    min_row=header_row + 1, max_col=max(resolved_headers.values())
                ),
                start=header_row + 1,
            ):
                values: dict[str, Any] = {}
                for key, col_index in resolved_headers.items():
                    cell = row_values[col_index - 1]
                    if cell.data_type == "e":
                        _fail("excel_source_value_invalid", f"{label} 源行 {source_row_number} 字段 {key} 为 Excel 错误。")
                    if cell.value is None and hasattr(cell, "coordinate"):
                        possible_formulas.append((source_sheet, source_row_number, col_index))
                    values[key] = cell.value
                if all(_is_blank(value) for value in values.values()):
                    continue
                source_rows.append((source_row_number, values))
            if possible_formulas:
                formulas = load_workbook(source_path, read_only=True, data_only=False)
                try:
                    for cell in _read_cells(formulas, possible_formulas).values():
                        if cell.data_type == "f":
                            _fail("excel_source_formula_empty",
                                  f"{source_sheet}!{cell.coordinate} 公式没有可用结果，请重算后核实。")
                finally:
                    formulas.close()
            if not source_rows:
                _fail(
                    "excel_no_source_rows",
                    f"{label} 在源表 {source_sheet} 第 {header_row} 行表头下没有数据行。",
                )

            target_cols = [spec[1] for spec in map_specs]
            if len(set(target_cols)) != len(target_cols):
                _fail(
                    "excel_duplicate_target",
                    f"{label}.map 存在重复的目标列。",
                )
            # Determine how many existing blank target rows are usable. We
            # never insert or shift rows.
            merged_lookup = merged_cache.get(sheet_name)
            if merged_lookup is None:
                merged_lookup = _build_merged_lookup(target_ws)
                merged_cache[sheet_name] = merged_lookup
            if last_data_row is not _MISSING:
                capacity = int(last_data_row) - first_data_row + 1
            elif stop_key_col is not None:
                stop_row = None
                try:
                    max_row = target_ws.max_row
                except Exception:
                    max_row = first_data_row
                for row_idx in range(first_data_row, max_row + 1):
                    cell_value = target_ws.cell(
                        row=row_idx, column=stop_key_col
                    ).value
                    if (
                        cell_value is not None
                        and str(cell_value).strip() == str(stop_label).strip()
                    ):
                        stop_row = row_idx
                        break
                if stop_row is None:
                    _fail(
                        "excel_stop_label_not_found",
                        f"{label} 在 {sheet_name} 中找不到 stopLabel。",
                    )
                capacity = stop_row - first_data_row
                if capacity < 0:
                    capacity = 0
            else:
                capacity = 0
                try:
                    max_row = target_ws.max_row
                except Exception:
                    max_row = first_data_row - 1
                for row_idx in range(first_data_row, max_row + 1):
                    blocked = False
                    for col_idx in target_cols:
                        cell = target_ws.cell(row=row_idx, column=col_idx)
                        if (
                            _is_formula(cell)
                            or _merged_range(target_ws, row_idx, col_idx, lookup=merged_lookup) is not None
                            or not _is_blank(cell.value)
                        ):
                            blocked = True
                            break
                    if blocked:
                        break
                    capacity += 1
            if len(source_rows) > capacity:
                _fail(
                    "excel_row_overflow",
                    f"{label} 源数据 {len(source_rows)} 行 > 目标 {sheet_name} 可写空行 {capacity} 个；"
                    "本工具不插入行，已拒绝写入。",
                )
            # Validate all target cells we may write before creating the plan.
            for offset, (_source_row, _values) in enumerate(source_rows):
                target_row = first_data_row + offset
                for _col in target_cols:
                    _ensure_blank_target(
                        target_ws, target_row, _col, sheet=sheet_name, merged_lookup=merged_lookup
                    )
            # Build per-cell writes. Blank source cells are left blank.
            for offset, (source_row_number, values) in enumerate(source_rows):
                target_row = first_data_row + offset
                for source_key, target_col, value_type, is_money in map_specs:
                    converted = _convert_row_value(
                        values.get(source_key),
                        value_type,
                        f"{label} 源行 {source_row_number} 字段 {source_key}",
                    )
                    if converted is None:
                        continue
                    op_value, text_flag = converted
                    add_op(
                        sheet_name,
                        target_row,
                        target_col,
                        op_value,
                        text_flag,
                        date_flag=value_type == "date",
                        skip=is_money and _is_zero(op_value),
                    )
            if capacity > len(source_rows):
                # Do not fail for a few spare rows: explicit ranges commonly
                # reserve room for later additions. Record a harmless count.
                pass

        if not ops and not skipped:
            _fail(
                "excel_no_writes",
                "profile 预检后没有任何可写单元格（源值均为空）；已拒绝生成空输出。",
            )
        return {
            "ops": ops,
            "expected": planned_targets,
            "skippedZeroAmounts": len(skipped),
            "skippedZeroTargets": sorted(skipped),
            "cellCount": sum(len(items) for items in ops.values()),
            "sheetCounts": sheet_counts,
            "warnings": [],
        }
    finally:
        source_wb.close()
        template_wb.close()


def _init_cells_result(
    template_path: str | Path | None,
    data_path: str | Path | None,
    out_path: str | Path | None,
    profile_path: str | Path | None,
) -> dict[str, Any]:
    return {
        "command": "fill",
        "kind": "excel",
        "passed": False,
        "exitCode": 1,
        "template": str(template_path) if template_path is not None else None,
        "data": str(data_path) if data_path is not None else None,
        "out": str(out_path) if out_path is not None else None,
        "profile": str(profile_path) if profile_path is not None else None,
        "fill": {
            "attempted": False,
            "engine": "xlsx_fast",
            "succeeded": False,
            "plannedCells": None,
            "writtenCells": None,
        },
        "verification": None,
        "failures": [],
        "warnings": [],
    }


def _finish_cells_result(
    result: dict[str, Any],
    started: float,
    passed: bool,
    exit_code: int,
) -> dict[str, Any]:
    result["passed"] = bool(passed)
    result["exitCode"] = int(exit_code)
    result["elapsedMs"] = int((time.perf_counter() - started) * 1000)
    return result


def _prepare_cells_job(
    result: dict[str, Any],
    *,
    template_path: Path,
    data_path: Path,
    out_path: Path,
    profile_path: Path | None,
    temp_root: Path,
    started: float,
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
    require_tie: bool = False,
    check_hygiene: bool = False,
    sarif: str | None = None,
) -> dict[str, Any]:
    """Validate and plan one cells job without running the write engine."""

    failures = result["failures"]
    warnings = result["warnings"]
    temp_out = temp_root / f"filled{template_path.suffix.lower()}"

    def add_failure(failure_type: str, message: str) -> None:
        failures.append({"type": failure_type, "message": message})

    def done(passed: bool = False, exit_code: int = 2) -> dict[str, Any]:
        _finish_cells_result(result, started, passed, exit_code)
        return {
            "result": result,
            "finished": True,
            "require_tie": require_tie,
            "temp_root": temp_root,
            "temp_out": temp_out,
            "plan": None,
        }

    try:
        if template_path.suffix.lower() != ".xlsx":
            _fail(
                "excel_template_unsupported",
                "Excel 快速填写第一版只支持 .xlsx 模板；.xlsm 请先用后续版本或另存为 .xlsx。",
            )
        if data_path.suffix.lower() not in {".xlsx", ".xlsm"}:
            _fail(
                "excel_data_unsupported",
                "源数据只支持 .xlsx / .xlsm 工作簿。",
            )
        if out_path.suffix.lower() != ".xlsx":
            _fail(
                "excel_output_unsupported",
                "Excel 输出路径必须以 .xlsx 结尾。",
            )
        if not template_path.is_file():
            _fail("excel_template_missing", "Excel 模板不存在。")
        if not data_path.is_file():
            _fail("excel_data_missing", "源数据工作簿不存在。")
        if profile_path is None:
            _fail("excel_profile_required", "Excel 填写必须提供 --profile。")
        if not profile_path.is_file():
            _fail("excel_profile_missing", "Excel profile 文件不存在。")
        if out_path.exists() and out_path.is_dir():
            _fail("excel_output_is_dir", "--out 指向的是目录，请提供工作簿文件路径。")
        if _same_path(out_path, template_path):
            _fail("excel_output_same_as_input", "输出路径不得与模板相同。")
        if _same_path(out_path, data_path):
            _fail("excel_output_same_as_input", "输出路径不得与源数据相同。")
        if _same_path(out_path, profile_path):
            _fail("excel_output_same_as_input", "输出路径不得与 profile 相同。")
        if out_path.exists() and not overwrite and not dry_run:
            _fail(
                "excel_output_exists",
                "输出文件已存在；传 --overwrite 允许覆盖。",
            )
        profile_data = _load_profile(profile_path)
        if require_tie:
            _fail(
                "require_tie_unsupported",
                "--require-tie 仅支持 kind=subject/expense 的 Excel profile；cells profile 没有对应的 tie 评估。",
            )
        plan = _plan_cells(
            template_path=template_path,
            data_path=data_path,
            profile=profile_data,
            profile_dir=profile_path.parent,
        )
        warnings.extend(plan["warnings"])
        result["fill"]["plannedCells"] = plan["cellCount"]
        result["fill"]["sheetCounts"] = plan["sheetCounts"]
        result["plan"] = {
            "cellCount": plan["cellCount"],
            "sheetCounts": plan["sheetCounts"],
        }
        if plan.get("skippedZeroAmounts"):
            result["plan"]["skippedZeroAmounts"] = plan["skippedZeroAmounts"]
        if dry_run:
            result["dryRun"] = True
            return done(True, 0)

        xlsx_fast, audit_verify = _discover_tools(verifier)
        result["fill"]["enginePath"] = str(xlsx_fast)
        result["fill"]["verifierPath"] = str(audit_verify)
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
        if recalc and not verify:
            warnings.append(
                {
                    "type": "excel_recalc_skipped",
                    "message": "未启用填后审核，--recalc 未执行。",
                }
            )
        return {
            "result": result,
            "finished": False,
            "plan": plan,
            "template_path": template_path,
            "data_path": data_path,
            "out_path": out_path,
            "profile_path": profile_path,
            "profile_data": profile_data,
            "temp_root": temp_root,
            "temp_out": temp_out,
            "effective_verify": effective_verify,
            "xlsx_fast": xlsx_fast,
            "audit_verify": audit_verify,
            "audit_path": audit_verify,
            "verify": verify,
            "require_tie": require_tie,
            "started": started,
            "overwrite": overwrite,
        }
    except _FillError as exc:
        add_failure(exc.failure_type, exc.message)
        return done(False, exc.exit_code)
    except Exception as exc:
        add_failure("excel_unexpected_error", f"{type(exc).__name__}: {exc}")
        return done(False, 2)


def _validate_cells_patch_item(
    item: Any,
    plan: dict[str, Any],
    temp_out: Path,
    result: dict[str, Any],
    engine_exit_code: Any,
    stdout_tail: str = "",
    stderr_tail: str = "",
) -> None:
    """Validate one xlsx_fast patch result and record engine fields."""

    result["fill"]["engineExitCode"] = engine_exit_code
    result["fill"]["engineStdoutTail"] = (stdout_tail or "")[-4000:]
    result["fill"]["engineStderrTail"] = (stderr_tail or "")[-4000:]
    if not isinstance(item, dict):
        _fail(
            "excel_engine_failed",
            "xlsx_fast 任务记录不完整。",
            exit_code=1,
        )
    if item.get("ok") is not True:
        _fail(
            "excel_engine_failed",
            str(item.get("error") or "xlsx_fast 报告失败。"),
            exit_code=1,
        )
    actual_written = item.get("writtenCells")
    result["fill"]["writtenCells"] = actual_written
    if type(actual_written) is not int or actual_written != plan["cellCount"]:
        _fail(
            "excel_engine_count_mismatch",
            f"xlsx_fast 报告写入 {actual_written} 格，计划写入 {plan['cellCount']} 格；已拒绝交付。",
            exit_code=1,
        )
    if not temp_out.is_file():
        _fail(
            "excel_engine_no_output",
            "xlsx_fast 未生成输出文件。",
            exit_code=1,
        )


def _finalize_cells_verified_job(
    prepared: dict[str, Any],
    *,
    verification: Any,
    verify_exit_code: int,
) -> dict[str, Any]:
    result = prepared["result"]
    started = prepared["started"]
    result["verification"] = verification
    missing = _missing_audit_checks(verification, prepared["effective_verify"])
    if missing:
        result["failures"].append(
            {
                "type": "excel_verification_incomplete",
                "message": "未取得完整审核结果：" + ", ".join(missing),
            }
        )
        return _finish_cells_result(result, started, False, 1)
    verification_passed = (
        verify_exit_code == 0
        and verification.get("passed") is True
        and not verification.get("failures")
        and not any(
            c.get("passed") is False
            for c in verification.get("checks", {}).values()
        )
        and not any(
            w.get("type") == "formula_modified"
            for w in verification.get("warnings", [])
        )
    )
    if not verification_passed:
        failure_count = None
        if isinstance(verification.get("failures"), list):
            failure_count = len(verification["failures"])
        message = "填后审核未通过"
        if failure_count is not None:
            message += f"（{failure_count} 项）"
        message += "；详情见 verification。"
        result["failures"].append(
            {"type": "excel_verification_failed", "message": message}
        )
        return _finish_cells_result(result, started, False, 1)
    _install_checked_workbook(
        prepared["temp_out"],
        prepared["out_path"],
        prepared["overwrite"],
        prepared["plan"]["expected"],
        result,
        expected_blank=prepared["plan"].get("skippedZeroTargets", ()),
    )
    return _finish_cells_result(result, started, True, 0)


def fill_excel(
    *,
    template: str | Path,
    data: str | Path,
    out: str | Path,
    profile: str | Path | None,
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
    require_tie: bool = False,
    excel_daemon: bool = False,
    check_hygiene: bool = False,
    sarif: str | None = None,
) -> dict[str, Any]:
    """Fill an .xlsx template from a cells profile, then verify it."""

    started = time.perf_counter()
    template_path = Path(template).expanduser().resolve()
    data_path = Path(data).expanduser().resolve()
    out_path = Path(out).expanduser().resolve()
    profile_path = (
        Path(profile).expanduser().resolve() if profile is not None else None
    )
    result = _init_cells_result(
        template_path, data_path, out_path, profile_path
    )
    failures = result["failures"]

    def add_failure(failure_type: str, message: str) -> None:
        failures.append({"type": failure_type, "message": message})

    try:
        with tempfile.TemporaryDirectory(prefix="quickfill-excel-") as temp_dir:
            temp_root = Path(temp_dir)
            prepared = _prepare_cells_job(
                result,
                template_path=template_path,
                data_path=data_path,
                out_path=out_path,
                profile_path=profile_path,
                temp_root=temp_root,
                started=started,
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
                require_tie=require_tie,
                check_hygiene=check_hygiene,
                sarif=sarif,
            )
            if prepared.get("finished"):
                return result
            plan = prepared["plan"]
            temp_out = prepared["temp_out"]
            manifest_path = temp_root / "manifest.json"
            manifest_path.write_text(
                json.dumps(plan["ops"], ensure_ascii=False),
                encoding="utf-8",
            )
            engine_cmd = [
                sys.executable,
                "-B",
                str(prepared["xlsx_fast"]),
                "patch",
                "--template",
                str(template_path),
                "--output",
                str(temp_out),
                "--manifest",
                str(manifest_path),
            ]
            result["fill"]["command"] = engine_cmd
            result["fill"]["attempted"] = True
            try:
                engine_proc = run_process(engine_cmd)
            except Exception as exc:
                add_failure("excel_engine_exception", f"调用 xlsx_fast 失败：{exc}")
                return _finish_cells_result(result, started, False, 1)
            engine_report = _parse_json_output(engine_proc.stdout)
            if engine_proc.returncode != 0 or engine_report is None:
                if engine_report is not None and engine_report.get("error"):
                    message = str(engine_report.get("error"))
                else:
                    message = (
                        f"xlsx_fast patch 退出码 {engine_proc.returncode} 或未返回 JSON。"
                    )
                result["fill"]["engineExitCode"] = engine_proc.returncode
                result["fill"]["engineStdoutTail"] = engine_proc.stdout[-4000:]
                result["fill"]["engineStderrTail"] = engine_proc.stderr[-4000:]
                add_failure("excel_engine_failed", message)
                return _finish_cells_result(result, started, False, 1)
            try:
                _validate_cells_patch_item(
                    engine_report,
                    plan,
                    temp_out,
                    result,
                    engine_proc.returncode,
                    engine_proc.stdout,
                    engine_proc.stderr,
                )
            except _FillError as exc:
                add_failure(exc.failure_type, exc.message)
                return _finish_cells_result(result, started, False, exc.exit_code)

            if not verify:
                _install_checked_workbook(
                    temp_out,
                    out_path,
                    overwrite,
                    plan["expected"],
                    result,
                    expected_blank=plan.get("skippedZeroTargets", ()),
                )
                return _finish_cells_result(result, started, True, 0)

            verify_cmd = _verification_command(
                prepared["audit_verify"],
                temp_out,
                template_path,
                prepared["effective_verify"],
            )
            result["verificationCommand"] = verify_cmd
            verify_env: dict[str, str] | None = None
            if (
                prepared["effective_verify"].get("recalc") is True
                and is_daemon_enabled(excel_daemon)
            ):
                verify_env = {"WORKPAPER_EXCEL_DAEMON": "1"}
            try:
                if verify_env is None:
                    verify_proc = run_process(verify_cmd)
                else:
                    verify_proc = run_process(verify_cmd, env=verify_env)
            except Exception as exc:
                add_failure("excel_verify_exception", f"调用填后审核失败：{exc}")
                return _finish_cells_result(result, started, False, 1)
            verification = _parse_json_output(verify_proc.stdout)
            if verification is None:
                add_failure(
                    "excel_verify_output_invalid",
                    f"填后审核未返回可解析的 JSON（退出码 {verify_proc.returncode}）。",
                )
                result["verification"] = {
                    "passed": False,
                    "parseError": True,
                    "exitCode": verify_proc.returncode,
                    "stdoutTail": verify_proc.stdout[-4000:],
                    "stderrTail": verify_proc.stderr[-4000:],
                }
                return _finish_cells_result(result, started, False, 1)
            return _finalize_cells_verified_job(
                prepared,
                verification=verification,
                verify_exit_code=verify_proc.returncode,
            )
    except _FillError as exc:
        add_failure(exc.failure_type, exc.message)
        return _finish_cells_result(result, started, False, exc.exit_code)
    except Exception as exc:
        add_failure("excel_unexpected_error", f"{type(exc).__name__}: {exc}")
        return _finish_cells_result(result, started, False, 2)


def fill_excel_from_args(args: Any) -> dict[str, Any]:
    profile_value = getattr(args, "profile", None)
    if profile_value:
        try:
            with Path(profile_value).expanduser().open("r", encoding="utf-8-sig") as handle:
                profile_obj = json.load(handle)
        except (OSError, ValueError):
            # The cells profile loader reports missing or malformed input.
            profile_obj = None
        if isinstance(profile_obj, dict) and profile_obj.get("kind") in ("expense", "subject"):
            from .expense_fill import fill_expense_from_args

            return fill_expense_from_args(args)
    return fill_excel(**_excel_options(args))
