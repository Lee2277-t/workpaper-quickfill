"""Shared Excel value, delivery and verifier contracts for all three profile kinds."""

from __future__ import annotations

import json
import math
import os
import re
import shutil
import sys
import tempfile
from datetime import date, datetime, time as datetime_time, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Sequence

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string

from .runner import parse_year_args, publish_staged_file
from .errors import _FillError, _fail


VERIFIER_ENV_KEYS = ("WORKPAPER_VERIFIER_HOME", "WORKPAPER_VERIFIER_PATH")
_CELL_RE = re.compile(r"^([A-Za-z]{1,3})([1-9]\d*)$")
_DATE_RE = re.compile(r"^(\d{4})([-/])(\d{2})\2(\d{2})$")
_MIN_DATE = date(1900, 3, 1)
_MAX_DATE = date(9999, 12, 31)


def _is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value == "")


def _path_text(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    return text or None


def _same_path(left: Path, right: Path) -> bool:
    try:
        return os.path.normcase(str(left.resolve())) == os.path.normcase(
            str(right.resolve())
        )
    except OSError:
        return os.path.normcase(str(left.absolute())) == os.path.normcase(
            str(right.absolute())
        )


def _parse_cell(ref: Any, label: str) -> tuple[int, int]:
    if not isinstance(ref, str):
        _fail("excel_profile_invalid", f"{label} 必须是单元格坐标字符串。")
    text = ref.strip().replace("$", "").upper()
    if not _CELL_RE.fullmatch(text):
        _fail("excel_profile_invalid", f"{label} 不是有效的单元格坐标。")
    try:
        col_letter, row = coordinate_from_string(text)
        return int(row), column_index_from_string(col_letter)
    except Exception:
        _fail("excel_profile_invalid", f"{label} 不是有效的单元格坐标。")


def _values_equal(left: Any, right: Any) -> bool:
    if _is_blank(left) and _is_blank(right):
        return True
    if isinstance(left, bool) or isinstance(right, bool):
        return left is right
    if isinstance(left, (int, float, Decimal)) and isinstance(
        right, (int, float, Decimal)
    ):
        try:
            return Decimal(str(left)) == Decimal(str(right))
        except InvalidOperation:
            return left == right
    return left == right


def _date_value(value: Any, label: str) -> str:
    """Return strict ISO ``YYYY-MM-DD`` or fail for an invalid date input."""

    if isinstance(value, datetime):
        parsed = value.date()
    elif isinstance(value, date):
        parsed = value
    elif isinstance(value, str):
        text = value.strip()
        match = _DATE_RE.fullmatch(text)
        if match is None:
            _fail(
                "excel_source_value_invalid",
                f"{label} 不是有效的日期（仅支持 YYYY-MM-DD 或 YYYY/MM/DD）。",
            )
        try:
            parsed = date(
                int(match.group(1)), int(match.group(3)), int(match.group(4))
            )
        except ValueError:
            _fail("excel_source_value_invalid", f"{label} 不是有效的日历日期。")
    else:
        _fail("excel_source_value_invalid", f"{label} 不是有效的日期。")
    if parsed < _MIN_DATE or parsed > _MAX_DATE:
        _fail(
            "excel_source_value_invalid",
            f"{label} 日期必须在 1900-03-01 至 9999-12-31 之间。",
        )
    return parsed.isoformat()


def _date_readback_matches(cell: Any, expected_iso: str) -> bool:
    """Compare a date write with openpyxl's date/datetime or Excel serial."""

    value = cell.value
    if isinstance(value, datetime):
        return value.date().isoformat() == expected_iso
    if isinstance(value, date):
        return value.isoformat() == expected_iso
    if value is None or isinstance(value, bool):
        return False
    if isinstance(value, (int, float, Decimal)):
        if str(getattr(cell, "number_format", "") or "").strip().lower() != "general":
            return False
        try:
            number = Decimal(str(value))
        except InvalidOperation:
            return False
        if not number.is_finite() or number != number.to_integral_value():
            return False
        try:
            converted = date(1899, 12, 30) + timedelta(days=int(number))
        except (OverflowError, ValueError):
            return False
        if converted < _MIN_DATE or converted > _MAX_DATE:
            return False
        return converted.isoformat() == expected_iso
    return False


def _expected_cell_matches(cell: Any, expected: Any) -> bool:
    """Check one read-back cell against its plan expectation.

    A date expectation is the same mapping that the write plan carries:
    ``{"value": "YYYY-MM-DD", "date": True}``.
    """

    if cell is None or cell.data_type in ("f", "e"):
        return False
    if isinstance(expected, dict) and expected.get("date") is True:
        expected_iso = expected.get("value")
        if not isinstance(expected_iso, str):
            return False
        return _date_readback_matches(cell, expected_iso)
    return _values_equal(cell.value, expected)


def _text_value(value: Any, label: str) -> str:
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, (date, datetime_time)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return format(value, "f")
    if isinstance(value, float):
        if not math.isfinite(value):
            _fail("excel_source_value_invalid", f"{label} 不是有限数值。")
        return str(value)
    if isinstance(value, (str, int)):
        return str(value)
    _fail("excel_source_value_invalid", f"{label} 的类型不支持转换为文本。")
    return ""


def _number_value(value: Any, label: str) -> int | float:
    if isinstance(value, bool) or isinstance(value, (date, datetime, datetime_time)):
        _fail("excel_source_value_invalid", f"{label} 不是可识别的数值。")
    if isinstance(value, (int, float, Decimal)):
        number = Decimal(str(value))
    elif isinstance(value, str):
        text = value.strip()
        if "," in text and not re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?", text):
            _fail("excel_source_value_invalid", f"{label} 千分位格式有误。")
        text = text.replace(",", "")
        if not text:
            _fail("excel_source_value_invalid", f"{label} 不是可识别的数值。")
        try:
            number = Decimal(text)
        except InvalidOperation:
            _fail("excel_source_value_invalid", f"{label} 不是可识别的数值。")
    else:
        _fail("excel_source_value_invalid", f"{label} 不是可识别的数值。")
    if not number.is_finite():
        _fail("excel_source_value_invalid", f"{label} 不是有限数值。")
    if number and (not -307 <= number.adjusted() <= 307
                   or len("".join(map(str, number.as_tuple().digits)).rstrip("0")) > 15):
        _fail("excel_source_value_invalid", f"{label} 超出 Excel 可靠数值精度，编号请按文本处理。")
    if number == number.to_integral_value():
        return int(number)
    return float(number)


def _convert_fixed_value(
    value: Any,
    *,
    text_flag: Any,
    label: str,
    from_source: bool,
    value_type: str = "auto",
) -> tuple[Any, bool] | None:
    if text_flag is not None and not isinstance(text_flag, bool):
        _fail("excel_profile_invalid", f"{label}.text 必须是布尔值。")
    if from_source and _is_blank(value):
        _fail("excel_source_value_empty", f"{label} 引用的源单元格为空。")
    if value_type == "date":
        if text_flag:
            _fail(
                "excel_profile_invalid",
                f"{label}.text 不能与 type=date 同时使用。",
            )
        return _date_value(value, label), False
    if value_type == "number":
        if text_flag:
            _fail(
                "excel_profile_invalid",
                f"{label}.text 不能与 type=number 同时使用。",
            )
        return _number_value(value, label), False
    if value_type == "text":
        return _text_value(value, label), True
    if isinstance(value, bool):
        if text_flag:
            return _text_value(value, label), True
        return value, False
    if text_flag:
        return _text_value(value, label), True
    if isinstance(value, (int, float, Decimal)):
        return _number_value(value, label), False
    if isinstance(value, (datetime, date, datetime_time)):
        return _text_value(value, label), True
    if isinstance(value, str):
        return value, True
    if value is None and not from_source:
        _fail("excel_profile_invalid", f"{label}.value 不能为 null。")
    _fail("excel_profile_invalid", f"{label} 的值类型不受支持。")
    return None


def _parse_source_ref(
    source_wb: Any, default_sheet: str, ref: Any, label: str
) -> tuple[str, int, int]:
    if not isinstance(ref, str) or not ref.strip():
        _fail("excel_profile_invalid", f"{label}.source 必须是非空字符串（A1 或 Sheet!A1）。")
    raw = ref.strip()
    if "!" in raw:
        sheet_name, cell_ref = raw.rsplit("!", 1)
        sheet_name = sheet_name.strip()
        if sheet_name.startswith("'") and sheet_name.endswith("'"):
            sheet_name = sheet_name[1:-1].replace("''", "'")
        if not sheet_name:
            _fail("excel_source_ref_invalid", f"{label}.source 的工作表名为空。")
    else:
        sheet_name, cell_ref = default_sheet, raw
    if sheet_name not in source_wb.sheetnames:
        _fail(
            "excel_source_sheet_missing",
            f"{label}.source 指向的源工作表 {sheet_name!r} 不存在。",
        )
    cell_ref = cell_ref.strip().replace("$", "").upper()
    if not _CELL_RE.fullmatch(cell_ref):
        _fail("excel_source_ref_invalid", f"{label}.source 只支持单个单元格坐标。")
    row, col = _parse_cell(cell_ref, label)
    return sheet_name, row, col


def _read_cells(book: Any, targets: Any) -> dict[tuple[str, int, int], Any]:
    """Group sparse requests so a read-only worksheet is streamed only once."""
    sheets = {}
    for sheet, row, col in targets:
        sheets.setdefault(sheet, {}).setdefault(row, set()).add(col)
    result = {}
    for sheet, rows in sheets.items():
        width = max(max(cols) for cols in rows.values())
        first = min(rows)
        stream = book[sheet].iter_rows(min_row=first, max_row=max(rows), max_col=width)
        for n, cells in enumerate(stream, first):
            for col in rows.get(n, ()):
                result[sheet, n, col] = cells[col - 1]
    return result


def _install_checked_workbook(
    temp: Path,
    out: Path,
    overwrite: bool,
    expected: dict,
    result: dict,
    *,
    expected_blank: Sequence[tuple[str, int, int]] = (),
) -> None:
    """Check the final saved values after any recalculation, then publish once."""
    blank_targets = list(expected_blank or ())
    book = load_workbook(temp, read_only=True, data_only=False, keep_links=False)
    try:
        actual = _read_cells(book, [*expected, *blank_targets])
        for key, value in expected.items():
            cell = actual.get(key)
            if not _expected_cell_matches(cell, value):
                sheet, row, col = key
                _fail("excel_readback_mismatch",
                      f"填后回读与计划不一致：{sheet}!{get_column_letter(col)}{row}。", exit_code=1)
        for key in blank_targets:
            cell = actual.get(key)
            if cell is not None and not _is_blank(cell.value):
                sheet, row, col = key
                _fail(
                    "excel_readback_mismatch",
                    f"跳过的零金额目标格不为空（可能残余或误写入旧值）：{sheet}!{get_column_letter(col)}{row}。",
                    exit_code=1,
                )
    finally:
        book.close()
    result["fill"]["verifiedCells"] = len(expected)
    out.parent.mkdir(parents=True, exist_ok=True)
    try:
        with tempfile.TemporaryDirectory(dir=out.parent, prefix=".quickfill-") as folder:
            staged = Path(folder) / out.name
            shutil.move(str(temp), str(staged))
            publish_staged_file(staged, out, overwrite)
    except FileExistsError:
        _fail("excel_output_exists", "输出文件在审核期间出现，未覆盖。")
    except OSError as exc:
        _fail("excel_output_move_failed", f"安装审核后文件失败：{exc}", exit_code=1)
    result["fill"]["succeeded"] = True
    if result.get("verification"):
        result["verification"]["delivered"] = str(out)


def _validate_verify_flags(cfg: dict) -> None:
    for flag in ("allowPlaceholders", "recalc"):
        if flag in cfg and type(cfg[flag]) is not bool:
            _fail("excel_profile_invalid", f"verify.{flag} 必须是布尔值。")


def _find_tool_dir(value: Any) -> Path | None:
    text = _path_text(value)
    if text is None:
        return None
    path = Path(text).expanduser()
    if path.is_file():
        if path.name in {"audit_verify.py", "xlsx_fast.py"}:
            return path.parent
        return None
    if path.is_dir():
        return path
    return None


def _discover_tools(verifier: str | Path | None = None) -> tuple[Path, Path]:
    """Locate audit_verify.py and xlsx_fast.py without assuming a drive."""

    candidates: list[tuple[str, Any]] = []
    if verifier:
        candidates.append(("--verifier", verifier))
    for key in VERIFIER_ENV_KEYS:
        value = os.environ.get(key)
        if value:
            candidates.append((key, value))
    project_root = Path(__file__).resolve().parent.parent
    auto_dirs = [
        Path.cwd() / "workpaper-verifier",
        project_root.parent / "workpaper-verifier",
        project_root / "workpaper-verifier",
        Path.cwd().parent / "workpaper-verifier",
    ]
    for index, path in enumerate(auto_dirs):
        candidates.append((f"自动发现[{index}]", path))

    attempts: list[str] = []
    explicit_given = bool(verifier)
    seen: set[str] = set()
    for source, value in candidates:
        tool_dir = _find_tool_dir(value)
        if tool_dir is None:
            attempts.append(f"{source}: {value}")
            if source in ("--verifier",) or source in VERIFIER_ENV_KEYS:
                if source == "--verifier":
                    _fail(
                        "excel_verifier_invalid",
                        "--verifier 必须指向 workpaper-verifier 目录、audit_verify.py 或 xlsx_fast.py。",
                    )
            continue
        key = os.path.normcase(str(tool_dir.resolve()))
        if key in seen:
            continue
        seen.add(key)
        xlsx_fast = tool_dir / "xlsx_fast.py"
        audit = tool_dir / "audit_verify.py"
        if xlsx_fast.is_file() and audit.is_file():
            return xlsx_fast, audit
        attempts.append(f"{source}: {tool_dir}（缺少 xlsx_fast.py 或 audit_verify.py）")
        if explicit_given and source == "--verifier":
            _fail(
                "excel_verifier_missing",
                f"在 {tool_dir} 中找不到 audit_verify.py 和 xlsx_fast.py。",
            )
    _fail(
        "excel_verifier_missing",
        "找不到 workpaper-verifier 工具（需要 audit_verify.py 和 xlsx_fast.py）。"
        "请传 --verifier 指向该仓库或设置 WORKPAPER_VERIFIER_HOME。",
    )
    raise AssertionError("unreachable")


def _effective_verify_config(
    *,
    profile: dict[str, Any],
    profile_dir: Path,
    stale_years: Sequence[int] | Sequence[str],
    cutoff: str | None,
    tieout: str | None,
    cache_dir: str | None,
    allow_placeholders: bool,
    recalc: bool,
    check_hygiene: bool = False,
    sarif: str | None = None,
) -> dict[str, Any]:
    cfg = profile.get("verify") or {}
    profile_years: list[int] = []
    if not stale_years:
        raw_years = cfg.get("staleYears", cfg.get("stale_years", []))
        if raw_years is None:
            raw_years = []
        if isinstance(raw_years, (str, int)):
            raw_years = [raw_years]
        if not isinstance(raw_years, list):
            _fail("excel_profile_invalid", "profile.verify.staleYears 必须是数组。")
        try:
            profile_years = parse_year_args([str(item) for item in raw_years])
        except ValueError as exc:
            _fail("excel_profile_invalid", f"profile.verify.staleYears 无效：{exc}")
    else:
        profile_years = parse_year_args([str(item) for item in stale_years])
    if cutoff is None or cutoff == "":
        cutoff = cfg.get("cutoff")
    if tieout is None or tieout == "":
        tieout = cfg.get("tieout")
        if tieout:
            tieout = str((profile_dir / str(tieout)).resolve())
    elif tieout:
        tieout = str(Path(str(tieout)).expanduser().resolve())
    if cache_dir is None or cache_dir == "":
        cache_dir = cfg.get("cacheDir", cfg.get("cache_dir"))
        if cache_dir:
            cache_dir = str((profile_dir / str(cache_dir)).resolve())
    elif cache_dir:
        cache_dir = str(Path(str(cache_dir)).expanduser().resolve())
    allow_placeholders = bool(allow_placeholders or cfg.get("allowPlaceholders", False))
    recalc = bool(recalc or cfg.get("recalc", False))
    check_hygiene = bool(check_hygiene or cfg.get("checkHygiene", cfg.get("check_hygiene", False)))
    if sarif is None or sarif == "":
        raw_sarif = cfg.get("sarif")
        if raw_sarif:
            sarif = str((profile_dir / str(raw_sarif)).resolve())
    elif sarif:
        sarif = str(Path(str(sarif)).expanduser().resolve())
    out_cfg: dict[str, Any] = {
        "staleYears": profile_years,
        "cutoff": cutoff,
        "tieout": tieout,
        "cacheDir": cache_dir,
        "allowPlaceholders": allow_placeholders,
        "recalc": recalc,
    }
    if check_hygiene:
        out_cfg["checkHygiene"] = True
    if sarif:
        out_cfg["sarif"] = sarif
    return out_cfg


def _missing_audit_checks(report: dict, config: dict) -> list[str]:
    required = ["formulaPreservation", "excelErrors", "sumRanges"]
    if not config["allowPlaceholders"]:
        required.append("placeholders")
    for option, name in (("staleYears", "staleYear"), ("cutoff", "cutoffTrailingDates"), ("tieout", "tieout")):
        if config[option]:
            required.append(name)
    checks = report.get("checks") or {}
    return [name for name in required if not isinstance(checks.get(name), dict)
            or checks[name].get("checked") is not True or type(checks[name].get("passed")) is not bool]


def _parse_json_output(text: str) -> dict[str, Any] | None:
    raw = text.lstrip("\ufeff").strip()
    if not raw:
        return None
    candidates = [raw]
    start = raw.find("{")
    end = raw.rfind("}")
    if start != -1 and end > start:
        candidates.append(raw[start : end + 1])
    for candidate in candidates:
        try:
            data = json.loads(candidate)
        except Exception:
            continue
        if isinstance(data, dict):
            return data
    return None



def _verification_command(audit: Path, delivered: Path, template: Path, config: dict,
                          *, already_recalculated: bool = False) -> list[str]:
    command = [sys.executable, "-B", str(audit), "verify",
               "--delivered", str(delivered), "--template", str(template)]
    for year in config["staleYears"]:
        command.extend(["--stale-year", str(year)])
    for key, flag in (("cutoff", "--cutoff"), ("tieout", "--tieout"), ("cacheDir", "--cache-dir")):
        if config[key]:
            command.extend([flag, str(config[key])])
    if config["allowPlaceholders"]:
        command.append("--allow-placeholders")
    if config.get("checkHygiene"):
        command.append("--check-hygiene")
    if config.get("sarif"):
        command.extend(["--sarif", str(config["sarif"])])
    if config["recalc"] and not already_recalculated:
        command.append("--recalc")
    return command


def _excel_options(args: Any) -> dict[str, Any]:
    opts = dict(
        template=args.template,
        data=args.data,
        out=args.out,
        profile=args.profile,
        dry_run=bool(getattr(args, "dry_run", False)),
        overwrite=bool(getattr(args, "overwrite", False)),
        verify=not bool(getattr(args, "no_verify", False)),
        stale_years=parse_year_args(getattr(args, "stale_year", None)),
        cutoff=getattr(args, "cutoff", None),
        tieout=getattr(args, "tieout", None),
        cache_dir=getattr(args, "cache_dir", None),
        allow_placeholders=bool(getattr(args, "allow_placeholders", False)),
        recalc=bool(getattr(args, "recalc", False)),
        excel_daemon=bool(getattr(args, "excel_daemon", False)),
        verifier=getattr(args, "verifier", None),
        require_tie=bool(getattr(args, "require_tie", False)),
    )
    if getattr(args, "check_hygiene", False):
        opts["check_hygiene"] = True
    if getattr(args, "sarif", None):
        opts["sarif"] = args.sarif
    return opts
