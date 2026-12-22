"""Opt-in, work-copy-only repair of unquoted Chinese curly quotes in formulas.

The repair is deliberately narrow:

* only text outside ASCII double-quoted strings and single-quoted sheet names
  is rewritten (U+201C/U+201D -> U+0022);
* only the affected ``<c>`` elements are surgically edited in worksheet XML;
* every other ZIP entry keeps its original bytes and CRC;
* the output is staged and self-checked before an atomic publish;
* the source template is never modified.
"""

from __future__ import annotations

import hashlib
import json
import os
import posixpath
import re
import tempfile
import time
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

from openpyxl.formula.tokenizer import Token, Tokenizer

from .errors import _FillError
from .excel_common import _same_path
from .quote_preflight import scan_quote_issues
from .runner import publish_staged_file

_CURLY_OPEN = "\u201c"
_CURLY_CLOSE = "\u201d"
_QUOTE_RE = re.compile(r"^([A-Za-z]+)([1-9][0-9]*)$")
_VALUE_TAG_RE = re.compile(
    rb"<(?:[A-Za-z_][\w.-]*:)?v\b[^>]*?(?:/>|>.*?</(?:[A-Za-z_][\w.-]*:)?v\s*>)",
    re.DOTALL,
)
_REMOVE_ERROR_TYPE_RE = re.compile(
    rb"""\s+t\s*=\s*(?P<quote>["'])e(?P=quote)""", re.IGNORECASE
)
_CELL_TAG_RE = re.compile(
    rb"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)c\b(?P<attrs>[^>]*)>"
)
_R_ATTR_RE = re.compile(rb"""\sr\s*=\s*(?:"([^"]*)"|'([^']*)')""")
_F_TAG_RE = re.compile(
    rb"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)f\b(?P<attrs>[^>]*)>"
)
_CALC_PR_RE = re.compile(
    rb"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)calcPr\b(?P<attrs>[^>]*)>"
)
_FULL_CALC_ATTR_RE = re.compile(
    rb"""(\sfullCalcOnLoad\s*=\s*)(["'])([^"']*)\2""", re.IGNORECASE
)
_ROOT_WORKBOOK_RE = re.compile(
    rb"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)workbook\b"
)

_NO_REPAIR_NOTE = "模板不含未加引号的中文弯引号公式，无需修复。"


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _member(source_part: str, target: str) -> str:
    target = target.replace("\\", "/")
    if target.startswith("/"):
        return posixpath.normpath(target).lstrip("/")
    return posixpath.normpath(
        posixpath.join(posixpath.dirname(source_part), target)
    ).lstrip("/")


def _rels_part(part: str) -> str:
    return posixpath.join(
        posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels"
    )


def _relationships(archive: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str]]:
    try:
        root = ET.fromstring(archive.read(part))
    except KeyError:
        return {}
    result: dict[str, tuple[str, str]] = {}
    for element in root.iter():
        if _local_name(element.tag) != "Relationship":
            continue
        if (element.get("TargetMode") or "").lower() == "external":
            continue
        rel_id = element.get("Id")
        target = element.get("Target")
        if rel_id and target:
            result[rel_id] = (element.get("Type") or "", target)
    return result


def _workbook_part(archive: zipfile.ZipFile) -> str:
    for rel_type, target in _relationships(archive, "_rels/.rels").values():
        if rel_type.endswith("/officeDocument"):
            return _member("", target)
    return "xl/workbook.xml"


def _worksheet_parts(
    archive: zipfile.ZipFile, workbook_part: str
) -> list[tuple[str, str]]:
    root = ET.fromstring(archive.read(workbook_part))
    relationships = _relationships(archive, _rels_part(workbook_part))
    sheets: list[tuple[str, str]] = []
    for sheet in root.iter():
        if _local_name(sheet.tag) != "sheet":
            continue
        rel_id = None
        for key, value in sheet.attrib.items():
            if _local_name(key) == "id":
                rel_id = value
                break
        rel = relationships.get(rel_id or "")
        if rel is None or not rel[0].endswith("/worksheet"):
            continue
        sheets.append((sheet.get("name") or "", _member(workbook_part, rel[1])))
    return sheets


def _cell_key(reference: str) -> tuple[int, int]:
    match = _QUOTE_RE.fullmatch(reference)
    if match is None:
        return (10**9, 10**9)
    letters = match.group(1).upper()
    column = 0
    for letter in letters:
        column = column * 26 + (ord(letter) - 64)
    return (int(match.group(2)), column)


def _xml_text(value: str) -> bytes:
    return (
        value.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .encode("utf-8")
    )


def _validate_repaired_formula(repaired: str) -> None:
    candidate = repaired if repaired.startswith("=") else "=" + repaired
    try:
        tokens = Tokenizer(candidate).items
    except Exception as exc:  # TokenizerError / ValueError / parser errors
        raise _FillError(
            "quote_repair_formula_invalid",
            f"中文弯引号修复后的公式无法通过词法验证：{exc}",
            exit_code=2,
        ) from exc
    for token in tokens:
        # openpyxl represents a quoted text literal as OPERAND/TEXT; keep the
        # type check too so the guard is independent of that representation.
        if token.type == Token.TEXT or (
            token.type == Token.OPERAND and token.subtype == Token.TEXT
        ):
            continue
        value = token.value or ""
        if _CURLY_OPEN in value or _CURLY_CLOSE in value:
            raise _FillError(
                "quote_repair_formula_invalid",
                f"中文弯引号修复后的公式仍含未加引号的弯引号：{value!r}",
                exit_code=2,
            )


def repair_formula_curly_quotes(formula: str) -> tuple[str, int]:
    """Replace unquoted Chinese curly quotes with ASCII double quotes.

    ASCII double-quoted strings (with ``""`` escapes) and single-quoted sheet
    names (with ``''`` escapes) are opaque: curly quotes inside them are kept.
    The returned count is the number of replaced characters.
    """

    if not isinstance(formula, str):
        raise _FillError(
            "quote_repair_formula_invalid",
            "待修复公式必须是字符串。",
            exit_code=2,
        )

    chars = list(formula)
    in_double_quote = False
    in_single_quote = False
    replacements = 0
    index = 0
    length = len(chars)
    while index < length:
        char = chars[index]
        if in_double_quote:
            if char == '"':
                if index + 1 < length and chars[index + 1] == '"':
                    index += 2
                    continue
                in_double_quote = False
            index += 1
            continue
        if in_single_quote:
            if char == "'":
                if index + 1 < length and chars[index + 1] == "'":
                    index += 2
                    continue
                in_single_quote = False
            index += 1
            continue
        if char == '"':
            in_double_quote = True
            index += 1
            continue
        if char == "'":
            in_single_quote = True
            index += 1
            continue
        if char == _CURLY_OPEN or char == _CURLY_CLOSE:
            chars[index] = '"'
            replacements += 1
        index += 1

    repaired = "".join(chars)
    if replacements:
        _validate_repaired_formula(repaired)
    return repaired, replacements


def _formula_nodes(raw: bytes) -> list[tuple[str, str | None]]:
    root = ET.fromstring(raw)
    formulas: list[tuple[str, str | None]] = []
    for cell in root.iterfind(".//{*}c"):
        reference = cell.get("r") or ""
        for child in cell:
            if _local_name(child.tag) == "f":
                formulas.append((reference, child.text))
                break
    return formulas


def _analyze_workbook(
    archive: zipfile.ZipFile,
) -> tuple[
    str,
    list[tuple[str, str]],
    list[dict[str, Any]],
    dict[str, list[dict[str, Any]]],
    int,
    dict[str, list[tuple[str, str | None]]],
]:
    workbook_part = _workbook_part(archive)
    sheets = _worksheet_parts(archive, workbook_part)
    all_repairs: list[dict[str, Any]] = []
    repairs_by_part: dict[str, list[dict[str, Any]]] = {}
    snapshots: dict[str, list[tuple[str, str | None]]] = {}
    unchanged = 0

    for sheet_name, part in sheets:
        raw = archive.read(part)
        formulas = _formula_nodes(raw)
        snapshots[part] = formulas
        part_repairs: list[dict[str, Any]] = []
        for formula_index, (reference, text) in enumerate(formulas):
            if not text:
                continue
            repaired, replacements = repair_formula_curly_quotes(text)
            if replacements == 0:
                unchanged += 1
                continue
            if not reference:
                raise _FillError(
                    "quote_repair_worksheet_invalid",
                    f"工作表 {sheet_name or part} 存在缺少 r 属性的公式单元格，无法定位修复。",
                    exit_code=2,
                )
            part_repairs.append(
                {
                    "sheet": sheet_name,
                    "cell": reference,
                    "before": text,
                    "after": repaired,
                    "replacements": replacements,
                    "part": part,
                    "formulaIndex": formula_index,
                }
            )
        if part_repairs:
            part_repairs.sort(key=lambda item: _cell_key(item["cell"]))
            repairs_by_part[part] = part_repairs
            all_repairs.extend(part_repairs)

    return workbook_part, sheets, all_repairs, repairs_by_part, unchanged, snapshots


def _find_cell_spans(raw: bytes, reference: str) -> list[tuple[int, int, int, int]]:
    target = reference.encode("utf-8")
    spans: list[tuple[int, int, int, int]] = []
    for match in _CELL_TAG_RE.finditer(raw):
        attrs = match.group("attrs")
        attr_match = _R_ATTR_RE.search(attrs)
        if attr_match is None:
            continue
        value = (
            attr_match.group(1)
            if attr_match.group(1) is not None
            else attr_match.group(2)
        )
        if value != target:
            continue
        if attrs.rstrip().endswith(b"/"):
            continue
        prefix = match.group("prefix") or b""
        close_re = re.compile(rb"</" + re.escape(prefix) + rb"c\s*>")
        close_match = close_re.search(raw, match.end())
        if close_match is None:
            continue
        spans.append((match.start(), close_match.end(), match.end(), close_match.start()))
    return spans


def _rewrite_cell(cell: bytes, open_end: int, close_start: int, after: str) -> bytes:
    opening = cell[:open_end]
    body = cell[open_end:close_start]
    closing = cell[close_start:]
    opening = _REMOVE_ERROR_TYPE_RE.sub(b"", opening, count=1)
    body = _VALUE_TAG_RE.sub(b"", body)

    for formula_match in _F_TAG_RE.finditer(body):
        attrs = formula_match.group("attrs") or b""
        if attrs.rstrip().endswith(b"/"):
            continue
        prefix = formula_match.group("prefix") or b""
        close_re = re.compile(rb"</" + re.escape(prefix) + rb"f\s*>")
        close_match = close_re.search(body, formula_match.end())
        if close_match is None:
            raise _FillError(
                "quote_repair_worksheet_invalid",
                "目标公式 <f> 缺少结束标签，无法修复。",
                exit_code=2,
            )
        new_body = (
            body[: formula_match.end()]
            + _xml_text(after)
            + body[close_match.start() :]
        )
        return opening + new_body + closing
    raise _FillError(
        "quote_repair_worksheet_invalid",
        "目标单元格中未找到可修复的显式 <f> 公式节点。",
        exit_code=2,
    )


def _surgical_repair_worksheet(raw: bytes, repairs: list[dict[str, Any]]) -> bytes:
    located: list[tuple[tuple[int, int, int, int], dict[str, Any]]] = []
    for record in repairs:
        spans = _find_cell_spans(raw, record["cell"])
        if len(spans) != 1:
            raise _FillError(
                "quote_repair_worksheet_invalid",
                f"无法在原始工作表 XML 中唯一定位目标单元格 {record['cell']}（命中 {len(spans)} 处）。",
                exit_code=2,
            )
        located.append((spans[0], record))
    located.sort(key=lambda item: item[0][0])
    for previous, current in zip(located, located[1:]):
        if current[0][0] < previous[0][1]:
            raise _FillError(
                "quote_repair_worksheet_invalid",
                "目标单元格的原始 XML 区间发生重叠，拒绝修复。",
                exit_code=2,
            )
    output = bytearray(raw)
    for (start, end, open_end, close_start), record in reversed(located):
        cell = raw[start:end]
        rewritten = _rewrite_cell(
            cell, open_end - start, close_start - start, record["after"]
        )
        output[start:end] = rewritten
    return bytes(output)


def _set_full_calc_on_load(raw: bytes) -> bytes:
    match = _CALC_PR_RE.search(raw)
    if match is not None:
        prefix = match.group("prefix") or b""
        attrs = match.group("attrs") or b""
        attrs_core = attrs.rstrip()
        self_closing = attrs_core.endswith(b"/")
        if self_closing:
            attrs_core = attrs_core[:-1].rstrip()
        attr_match = _FULL_CALC_ATTR_RE.search(attrs_core)
        if attr_match is not None:
            quote = attr_match.group(2)
            new_core = (
                attrs_core[: attr_match.start()]
                + attr_match.group(1)
                + quote
                + b"1"
                + quote
                + attrs_core[attr_match.end() :]
            )
        else:
            new_core = attrs_core + b' fullCalcOnLoad="1"'
        new_tag = (
            b"<"
            + prefix
            + b"calcPr"
            + new_core
            + (b"/>" if self_closing else b">")
        )
        result = raw[: match.start()] + new_tag + raw[match.end() :]
    else:
        root_match = _ROOT_WORKBOOK_RE.search(raw)
        if root_match is None:
            raise _FillError(
                "quote_repair_workbook_invalid",
                "无法在 workbook.xml 中定位 workbook 根元素。",
                exit_code=2,
            )
        prefix = root_match.group("prefix") or b""
        new_tag = b"<" + prefix + b'calcPr fullCalcOnLoad="1"/>'
        ext_list = b"<" + prefix + b"extLst"
        insert_at = raw.find(ext_list)
        if insert_at < 0:
            closing = b"</" + prefix + b"workbook>"
            insert_at = raw.rfind(closing)
        if insert_at < 0:
            raise _FillError(
                "quote_repair_workbook_invalid",
                "无法确定 workbook.xml 中 calcPr 的插入位置。",
                exit_code=2,
            )
        result = raw[:insert_at] + new_tag + raw[insert_at:]
    try:
        ET.fromstring(result)
    except ET.ParseError as exc:
        raise _FillError(
            "quote_repair_workbook_invalid",
            f"更新 fullCalcOnLoad 后的 workbook.xml 无法解析：{exc}",
            exit_code=2,
        ) from exc
    return result


def _clone_zip_info(info: zipfile.ZipInfo) -> zipfile.ZipInfo:
    clone = zipfile.ZipInfo(info.filename, info.date_time)
    clone.compress_type = info.compress_type
    clone.external_attr = info.external_attr
    clone.flag_bits = info.flag_bits
    clone.internal_attr = info.internal_attr
    clone.create_system = info.create_system
    clone.create_version = info.create_version
    clone.extract_version = info.extract_version
    clone.comment = info.comment
    return clone


def _write_repaired_zip(
    source_path: Path,
    staged_path: Path,
    replacements: dict[str, bytes],
) -> None:
    with zipfile.ZipFile(source_path, "r") as source, zipfile.ZipFile(
        staged_path, "w", zipfile.ZIP_DEFLATED
    ) as destination:
        for info in source.infolist():
            if info.filename in replacements:
                data = replacements[info.filename]
            else:
                data = source.read(info.filename)
            destination.writestr(_clone_zip_info(info), data)


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _self_check_output(
    *,
    template_path: Path,
    staged_path: Path,
    template_sha: str,
    workbook_part: str,
    sheets: list[tuple[str, str]],
    formula_snapshots: dict[str, list[tuple[str, str | None]]],
    repairs: list[dict[str, Any]],
    target_parts: set[str],
    expected_unchanged: int,
) -> tuple[int, int]:
    current_template_sha = _sha256_file(template_path)
    if current_template_sha != template_sha:
        raise _FillError(
            "quote_repair_template_changed",
            "运行期间原始模板发生变化，已拒绝发布修复副本。",
            exit_code=2,
        )

    with zipfile.ZipFile(template_path, "r") as source_zip, zipfile.ZipFile(
        staged_path, "r"
    ) as output_zip:
        source_infos = source_zip.infolist()
        output_infos = output_zip.infolist()
        if [item.filename for item in source_infos] != [
            item.filename for item in output_infos
        ]:
            raise _FillError(
                "quote_repair_self_check_failed",
                "输出 ZIP 条目集合或顺序与模板不一致。",
                exit_code=2,
            )
        output_by_name = {item.filename: item for item in output_infos}
        crc_checked = 0
        for source_info in source_infos:
            if source_info.filename in target_parts:
                continue
            output_info = output_by_name.get(source_info.filename)
            if output_info is None:
                raise _FillError(
                    "quote_repair_self_check_failed",
                    f"输出 ZIP 缺少条目：{source_info.filename}。",
                    exit_code=2,
                )
            if (
                output_info.CRC != source_info.CRC
                or output_info.file_size != source_info.file_size
            ):
                raise _FillError(
                    "quote_repair_self_check_failed",
                    f"非目标组件与模板不一致：{source_info.filename}。",
                    exit_code=2,
                )
            crc_checked += 1

        output_workbook_root = ET.fromstring(output_zip.read(workbook_part))
        calc_pr = None
        for element in output_workbook_root.iter():
            if _local_name(element.tag) == "calcPr":
                calc_pr = element
                break
        if calc_pr is None or calc_pr.get("fullCalcOnLoad") != "1":
            raise _FillError(
                "quote_repair_self_check_failed",
                "输出工作簿的 calcPr 未设置 fullCalcOnLoad=\"1\"。",
                exit_code=2,
            )

        output_sheets = _worksheet_parts(output_zip, workbook_part)
        if output_sheets != sheets:
            raise _FillError(
                "quote_repair_self_check_failed",
                "输出工作簿的工作表清单与模板不一致。",
                exit_code=2,
            )

        repair_by_index: dict[tuple[str, int], dict[str, Any]] = {
            (record["part"], record["formulaIndex"]): record for record in repairs
        }
        unchanged = 0
        for _sheet_name, part in sheets:
            raw = output_zip.read(part)
            output_formulas = _formula_nodes(raw)
            template_formulas = formula_snapshots[part]
            if len(output_formulas) != len(template_formulas):
                raise _FillError(
                    "quote_repair_self_check_failed",
                    f"工作表 {part} 的公式数量与模板不一致。",
                    exit_code=2,
                )
            for formula_index, ((out_ref, out_text), (tpl_ref, tpl_text)) in enumerate(
                zip(output_formulas, template_formulas)
            ):
                if out_ref != tpl_ref:
                    raise _FillError(
                        "quote_repair_self_check_failed",
                        f"工作表 {part} 的公式单元格坐标顺序发生变化。",
                        exit_code=2,
                    )
                repair = repair_by_index.get((part, formula_index))
                if repair is not None:
                    if out_text != repair["after"] or tpl_text != repair["before"]:
                        raise _FillError(
                            "quote_repair_self_check_failed",
                            f"已修复公式与预期不一致：{repair['sheet']}!{repair['cell']}。",
                            exit_code=2,
                        )
                else:
                    if out_text != tpl_text:
                        raise _FillError(
                            "quote_repair_self_check_failed",
                            f"未修复公式文本发生变化：{part}!{tpl_ref}。",
                            exit_code=2,
                        )
                    if tpl_text:
                        unchanged += 1

        if unchanged != expected_unchanged:
            raise _FillError(
                "quote_repair_self_check_failed",
                f"未修复公式计数与模板扫描不一致：{unchanged} != {expected_unchanged}。",
                exit_code=2,
            )

    remaining = scan_quote_issues(staged_path)
    if remaining:
        raise _FillError(
            "quote_repair_preflight_not_empty",
            "修复后的工作簿仍命中 quote 预检：" + ", ".join(remaining),
            exit_code=2,
        )
    return crc_checked, unchanged


def _public_repair(record: dict[str, Any]) -> dict[str, Any]:
    return {
        "sheet": record["sheet"],
        "cell": record["cell"],
        "before": record["before"],
        "after": record["after"],
        "replacements": record["replacements"],
    }


def _display_path(value: Any) -> str | None:
    """Best-effort resolved path text for reporting; never raises."""

    if value is None:
        return None
    if isinstance(value, str) and value.strip() == "":
        return None
    try:
        return str(Path(value).expanduser().resolve())
    except Exception:
        return str(value)


def _failed_repair_result(
    *,
    template: Any,
    out: Any,
    dry_run: bool,
    failure_type: str,
    message: str,
    exit_code: int = 2,
) -> dict[str, Any]:
    """Build a single-job result shaped like :func:`repair_workbook_quotes`."""

    return {
        "command": "repair-quotes",
        "passed": False,
        "exitCode": int(exit_code),
        "template": _display_path(template),
        "out": _display_path(out),
        "dryRun": bool(dry_run),
        "changed": False,
        "templateSha256": None,
        "outputSha256": None,
        "repairedFormulaCount": 0,
        "unchangedFormulaCount": 0,
        "crcCheckedEntries": 0,
        "repairedCells": [],
        "failures": [{"type": failure_type, "message": message}],
        "warnings": [],
        "elapsedMs": 0,
    }


def _argument_failure(
    command: str,
    failure_type: str,
    message: str,
    *,
    exit_code: int = 2,
    template: Any = None,
    out: Any = None,
    dry_run: bool = False,
) -> dict[str, Any]:
    """Structured argument error for both single and batch callers."""

    if command == "repair-quotes-batch":
        return {
            "command": command,
            "passed": False,
            "exitCode": int(exit_code),
            "total": 0,
            "repairedCount": 0,
            "unchangedCount": 0,
            "failedCount": 0,
            "totalRepairedFormulas": 0,
            "results": [],
            "failures": [{"type": failure_type, "message": message}],
            "elapsedMs": 0,
        }
    return {
        "command": command,
        "passed": False,
        "exitCode": int(exit_code),
        "template": _display_path(template),
        "out": _display_path(out),
        "dryRun": bool(dry_run),
        "changed": False,
        "templateSha256": None,
        "outputSha256": None,
        "repairedFormulaCount": 0,
        "unchangedFormulaCount": 0,
        "crcCheckedEntries": 0,
        "repairedCells": [],
        "failures": [{"type": failure_type, "message": message}],
        "warnings": [],
        "elapsedMs": 0,
    }


def repair_workbook_quotes(
    *,
    template: str | Path,
    out: str | Path | None = None,
    overwrite: bool = False,
    dry_run: bool = False,
) -> dict[str, Any]:
    """Repair unquoted curly quotes in an Excel template's formulas.

    The source template is read-only.  Without ``dry_run`` the repaired copy is
    written to ``out`` via a staged, self-checked, atomic publish.
    """

    started = time.perf_counter()
    template_path = Path(template).expanduser().resolve()
    out_text = None if out is None or str(out).strip() == "" else str(out)
    out_path = Path(out_text).expanduser().resolve() if out_text is not None else None

    result: dict[str, Any] = {
        "command": "repair-quotes",
        "passed": False,
        "exitCode": 2,
        "template": str(template_path),
        "out": str(out_path) if out_path is not None else None,
        "dryRun": bool(dry_run),
        "changed": False,
        "templateSha256": None,
        "outputSha256": None,
        "repairedFormulaCount": 0,
        "unchangedFormulaCount": 0,
        "crcCheckedEntries": 0,
        "repairedCells": [],
        "failures": [],
        "warnings": [],
        "elapsedMs": 0,
    }

    def add_failure(failure_type: str, message: str, exit_code: int = 2) -> None:
        result["failures"].append({"type": failure_type, "message": message})
        result["passed"] = False
        result["exitCode"] = int(exit_code)

    try:
        if not template_path.is_file():
            raise _FillError(
                "quote_repair_template_missing", "模板文件不存在。", exit_code=2
            )
        if template_path.suffix.lower() not in {".xlsx", ".xlsm"}:
            raise _FillError(
                "quote_repair_template_unsupported",
                "仅支持 .xlsx / .xlsm 模板。",
                exit_code=2,
            )
        result["templateSha256"] = _sha256_file(template_path)

        if out_path is not None:
            if _same_path(out_path, template_path):
                raise _FillError(
                    "quote_repair_output_same_as_template",
                    "输出路径不得与模板相同。",
                    exit_code=2,
                )
            if out_path.exists() and out_path.is_dir():
                raise _FillError(
                    "quote_repair_output_is_dir",
                    "输出路径指向的是目录，请提供工作簿文件路径。",
                    exit_code=2,
                )
            if out_path.suffix.lower() != template_path.suffix.lower():
                raise _FillError(
                    "quote_repair_output_unsupported",
                    "输出路径后缀必须与模板一致（.xlsx 或 .xlsm）。",
                    exit_code=2,
                )
        if not dry_run:
            if out_path is None:
                raise _FillError(
                    "quote_repair_output_required",
                    "非 dry-run 必须提供 --out。",
                    exit_code=2,
                )
            if out_path.exists() and not overwrite:
                raise _FillError(
                    "quote_repair_output_exists",
                    "输出文件已存在；传 --overwrite 允许覆盖。",
                    exit_code=2,
                )

        try:
            with zipfile.ZipFile(template_path, "r") as archive:
                (
                    workbook_part,
                    sheets,
                    repairs,
                    repairs_by_part,
                    unchanged,
                    snapshots,
                ) = _analyze_workbook(archive)
        except zipfile.BadZipFile as exc:
            raise _FillError(
                "quote_repair_template_invalid",
                f"模板不是有效的 ZIP/OOXML 工作簿：{exc}",
                exit_code=2,
            ) from exc
        except ET.ParseError as exc:
            raise _FillError(
                "quote_repair_template_invalid",
                f"模板 XML 无法解析：{exc}",
                exit_code=2,
            ) from exc

        result["repairedFormulaCount"] = len(repairs)
        result["unchangedFormulaCount"] = unchanged
        result["repairedCells"] = [_public_repair(record) for record in repairs]
        result["changed"] = bool(repairs)

        if not repairs:
            result["passed"] = True
            result["exitCode"] = 0
            result["note"] = _NO_REPAIR_NOTE
        elif dry_run:
            result["passed"] = True
            result["exitCode"] = 0
        else:
            assert out_path is not None
            try:
                out_path.parent.mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                raise _FillError(
                    "quote_repair_staging_failed",
                    f"无法创建输出目录：{exc}",
                    exit_code=1,
                ) from exc

            replacements: dict[str, bytes] = {}
            try:
                with zipfile.ZipFile(template_path, "r") as source:
                    for part, part_repairs in repairs_by_part.items():
                        original_raw = source.read(part)
                        replacements[part] = _surgical_repair_worksheet(
                            original_raw, part_repairs
                        )
                    workbook_raw = source.read(workbook_part)
                    replacements[workbook_part] = _set_full_calc_on_load(workbook_raw)
                    target_parts = set(replacements)
                    with tempfile.TemporaryDirectory(
                        dir=out_path.parent, prefix=".quote-repair-"
                    ) as folder:
                        staged = Path(folder) / out_path.name
                        _write_repaired_zip(
                            template_path,
                            staged,
                            replacements,
                        )
                        crc_checked, verified_unchanged = _self_check_output(
                            template_path=template_path,
                            staged_path=staged,
                            template_sha=result["templateSha256"],
                            workbook_part=workbook_part,
                            sheets=sheets,
                            formula_snapshots=snapshots,
                            repairs=repairs,
                            target_parts=target_parts,
                            expected_unchanged=unchanged,
                        )
                        output_sha = _sha256_file(staged)
                        try:
                            publish_staged_file(staged, out_path, overwrite)
                        except FileExistsError as exc:
                            raise _FillError(
                                "quote_repair_output_exists",
                                "输出文件在发布前出现，未覆盖。",
                                exit_code=2,
                            ) from exc
                        except OSError as exc:
                            raise _FillError(
                                "quote_repair_publish_failed",
                                f"发布修复副本失败：{exc}",
                                exit_code=1,
                            ) from exc
            except zipfile.BadZipFile as exc:
                raise _FillError(
                    "quote_repair_template_invalid",
                    f"模板不是有效的 ZIP/OOXML 工作簿：{exc}",
                    exit_code=2,
                ) from exc

            result["unchangedFormulaCount"] = verified_unchanged
            result["crcCheckedEntries"] = crc_checked
            result["outputSha256"] = output_sha
            result["passed"] = True
            result["exitCode"] = 0
    except _FillError as exc:
        add_failure(exc.failure_type, exc.message, exc.exit_code)
    except Exception as exc:  # keep the CLI/reporting contract
        add_failure(
            "quote_repair_unexpected_error",
            f"{type(exc).__name__}: {exc}",
            2,
        )

    result["elapsedMs"] = int((time.perf_counter() - started) * 1000)
    return result


def repair_workbook_quotes_batch(
    jobs: Sequence[Mapping[str, Any]],
    *,
    overwrite: bool = False,
    dry_run: bool = False,
) -> dict[str, Any]:
    """Repair multiple workbooks, isolating every job's failure.

    Each job carries ``template`` and (unless it is a dry run) ``out``.  A job
    may override the batch-level ``overwrite`` / ``dry_run`` with its own
    ``overwrite`` / ``dryRun`` flag; the effective value is the logical OR.
    Two non-dry-run jobs that resolve to the same output path are both failed
    before anything is written, without affecting unrelated jobs.
    """

    started = time.perf_counter()
    if (
        jobs is None
        or isinstance(jobs, (str, bytes))
        or not isinstance(jobs, Sequence)
        or len(jobs) == 0
    ):
        return {
            "command": "repair-quotes-batch",
            "passed": False,
            "exitCode": 2,
            "total": 0,
            "repairedCount": 0,
            "unchangedCount": 0,
            "failedCount": 0,
            "totalRepairedFormulas": 0,
            "results": [],
            "failures": [
                {
                    "type": "quote_repair_batch_empty",
                    "message": "jobs 必须是非空数组。",
                }
            ],
            "elapsedMs": int((time.perf_counter() - started) * 1000),
        }

    items = list(jobs)
    total = len(items)
    results: list[dict[str, Any] | None] = [None] * total
    item_dry_flags: list[bool] = [False] * total
    item_overwrite_flags: list[bool] = [False] * total
    out_paths: dict[int, Path] = {}

    # Stage 1: cheap job-shape checks and per-job flag resolution.
    for index, item in enumerate(items):
        if not isinstance(item, Mapping):
            results[index] = _failed_repair_result(
                template=None,
                out=None,
                dry_run=dry_run,
                failure_type="quote_repair_batch_job_invalid",
                message=f"jobs[{index}] 必须是对象。",
            )
            continue
        item_dry = bool(
            dry_run
            or item.get("dryRun")
            or item.get("dry_run")
        )
        item_overwrite = bool(overwrite or item.get("overwrite"))
        item_dry_flags[index] = item_dry
        item_overwrite_flags[index] = item_overwrite
        template = item.get("template")
        out = item.get("out")
        if template is None or str(template).strip() == "":
            results[index] = _failed_repair_result(
                template=template,
                out=out,
                dry_run=item_dry,
                failure_type="quote_repair_template_missing",
                message=f"jobs[{index}] 缺少 template 模板路径。",
            )
            continue
        if not item_dry and out is not None and str(out).strip() != "":
            try:
                out_paths[index] = Path(str(out)).expanduser().resolve()
            except Exception:
                # Let repair_workbook_quotes report the invalid output path.
                continue

    # Stage 2: fail every non-dry-run output-path collision before writing.
    grouped: dict[str, list[int]] = {}
    for index, out_path in out_paths.items():
        grouped.setdefault(os.path.normcase(str(out_path)), []).append(index)
    for indexes in grouped.values():
        if len(indexes) < 2:
            continue
        for index in sorted(indexes):
            item = items[index]
            assert isinstance(item, Mapping)
            results[index] = _failed_repair_result(
                template=item.get("template"),
                out=item.get("out"),
                dry_run=item_dry_flags[index],
                failure_type="quote_repair_duplicate_output",
                message=(
                    f"jobs[{index}] 与其他任务写入同一输出路径：{out_paths[index]}；"
                    "该任务未执行。"
                ),
            )

    # Stage 3: run every remaining job in input order, isolating exceptions.
    for index, item in enumerate(items):
        if results[index] is not None:
            continue
        assert isinstance(item, Mapping)
        template = item.get("template")
        out = item.get("out")
        try:
            results[index] = repair_workbook_quotes(
                template=template,
                out=out,
                overwrite=item_overwrite_flags[index],
                dry_run=item_dry_flags[index],
            )
        except Exception as exc:
            results[index] = _failed_repair_result(
                template=template,
                out=out,
                dry_run=item_dry_flags[index],
                failure_type="quote_repair_unexpected_error",
                message=f"{type(exc).__name__}: {exc}",
            )

    final_results = [item for item in results if item is not None]
    repaired_count = sum(
        1
        for item in final_results
        if item.get("passed") and item.get("changed")
    )
    unchanged_count = sum(
        1
        for item in final_results
        if item.get("passed") and not item.get("changed")
    )
    failed_count = sum(1 for item in final_results if not item.get("passed"))
    total_repaired_formulas = sum(
        int(item.get("repairedFormulaCount") or 0) for item in final_results
    )
    passed = failed_count == 0 and total > 0
    if passed:
        exit_code = 0
    elif any(int(item.get("exitCode") or 0) == 1 for item in final_results):
        exit_code = 1
    else:
        exit_code = 2
    return {
        "command": "repair-quotes-batch",
        "passed": passed,
        "exitCode": exit_code,
        "total": total,
        "repairedCount": repaired_count,
        "unchangedCount": unchanged_count,
        "failedCount": failed_count,
        "totalRepairedFormulas": total_repaired_formulas,
        "results": final_results,
        "failures": [],
        "elapsedMs": int((time.perf_counter() - started) * 1000),
    }


_MANIFEST_PATH_FIELDS = ("template", "out")


def _resolve_manifest_job_paths(
    item: Mapping[str, Any], base_dir: Path
) -> dict[str, Any]:
    """Resolve template/out relative to the manifest's directory."""

    resolved = dict(item)
    for key in _MANIFEST_PATH_FIELDS:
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


def repair_workbook_quotes_from_args(args: Any) -> dict[str, Any]:
    """Adapt an argparse-like namespace to the single or batch repair entry.

    A single ``--template`` with no ``--out-dir`` / ``--manifest`` keeps the
    original single-file contract (``command='repair-quotes'``).  Repeated
    ``--template``, ``--out-dir`` or ``--manifest`` route to the batch entry.
    """

    raw_templates = getattr(args, "template", None)
    if raw_templates is None:
        templates: list[Any] = []
    elif isinstance(raw_templates, (str, Path)):
        templates = [raw_templates] if str(raw_templates).strip() else []
    elif isinstance(raw_templates, Sequence):
        templates = [
            value
            for value in raw_templates
            if value is not None and str(value).strip() != ""
        ]
    else:
        templates = [raw_templates]

    out = getattr(args, "out", None)
    out_dir = getattr(args, "out_dir", None)
    manifest = getattr(args, "manifest", None)
    overwrite = bool(getattr(args, "overwrite", False))
    dry_run = bool(getattr(args, "dry_run", False))
    has_out = out is not None and str(out).strip() != ""
    has_out_dir = out_dir is not None and str(out_dir).strip() != ""
    has_manifest = manifest is not None and str(manifest).strip() != ""
    batch_route = has_manifest or has_out_dir or len(templates) >= 2
    batch_command = "repair-quotes-batch" if batch_route else "repair-quotes"

    if has_manifest and (templates or has_out or has_out_dir):
        return _argument_failure(
            "repair-quotes-batch",
            "quote_repair_argument_conflict",
            "--manifest 不能与 --template、--out 或 --out-dir 同时使用。",
        )
    if has_out_dir and has_out:
        return _argument_failure(
            "repair-quotes-batch",
            "quote_repair_argument_conflict",
            "--out 与 --out-dir 不能同时使用。",
        )
    if not templates and not has_manifest:
        return _argument_failure(
            batch_command,
            "quote_repair_argument_missing",
            "缺少 --template 或 --manifest。",
        )

    if has_manifest:
        try:
            manifest_path = Path(str(manifest)).expanduser().resolve()
        except Exception as exc:
            return _argument_failure(
                "repair-quotes-batch",
                "quote_repair_manifest_invalid",
                f"无法解析 manifest 路径：{exc}",
            )
        if not manifest_path.is_file():
            return _argument_failure(
                "repair-quotes-batch",
                "quote_repair_manifest_missing",
                "manifest 文件不存在。",
            )
        try:
            with manifest_path.open("r", encoding="utf-8-sig") as handle:
                raw = json.load(handle)
        except Exception as exc:
            return _argument_failure(
                "repair-quotes-batch",
                "quote_repair_manifest_invalid",
                f"无法读取修复 manifest：{exc}",
            )
        if isinstance(raw, Mapping):
            raw_jobs = raw.get("jobs")
            if not isinstance(raw_jobs, list):
                return _argument_failure(
                    "repair-quotes-batch",
                    "quote_repair_manifest_invalid",
                    "manifest 顶层对象必须包含数组 jobs。",
                )
        elif isinstance(raw, list):
            raw_jobs = raw
        else:
            return _argument_failure(
                "repair-quotes-batch",
                "quote_repair_manifest_invalid",
                "manifest 顶层必须是对象或数组。",
            )
        jobs = [
            _resolve_manifest_job_paths(item, manifest_path.parent)
            if isinstance(item, Mapping)
            else item
            for item in raw_jobs
        ]
        return repair_workbook_quotes_batch(
            jobs, overwrite=overwrite, dry_run=dry_run
        )

    if batch_route:
        if has_out_dir:
            try:
                out_dir_path = Path(str(out_dir)).expanduser().resolve()
            except Exception as exc:
                return _argument_failure(
                    "repair-quotes-batch",
                    "quote_repair_argument_invalid",
                    f"无法解析 --out-dir 路径：{exc}",
                )
            if out_dir_path.exists() and not out_dir_path.is_dir():
                return _argument_failure(
                    "repair-quotes-batch",
                    "quote_repair_argument_invalid",
                    "--out-dir 指向的文件已存在且不是目录。",
                )
            jobs: list[dict[str, Any]] = []
            for template in templates:
                try:
                    template_name = Path(str(template)).expanduser().name
                except Exception:
                    template_name = None
                job: dict[str, Any] = {"template": template}
                if template_name:
                    job["out"] = str(out_dir_path / template_name)
                jobs.append(job)
        else:
            jobs = [{"template": template} for template in templates]
        return repair_workbook_quotes_batch(
            jobs, overwrite=overwrite, dry_run=dry_run
        )

    return repair_workbook_quotes(
        template=templates[0],
        out=out,
        overwrite=overwrite,
        dry_run=dry_run,
    )
