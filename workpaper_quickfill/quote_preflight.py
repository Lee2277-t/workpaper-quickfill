"""Read-only detection of IF formulas ending in paired curly quotes."""

from __future__ import annotations

import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from openpyxl.formula.tokenizer import Token, Tokenizer, TokenizerError
from openpyxl.utils.cell import column_index_from_string

_CURLY_PAIR = "\u201d\u201d"
_CURLY_QUOTE_UTF8 = "\u201d".encode("utf-8")
_CELL_RE = re.compile(r"^([A-Za-z]+)([1-9][0-9]*)$")


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _attr(element: ET.Element, name: str) -> str | None:
    for key, value in element.attrib.items():
        if _local(key) == name:
            return value
    return None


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
        if _local(element.tag) != "Relationship":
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


def _worksheet_parts(archive: zipfile.ZipFile):
    workbook_part = _workbook_part(archive)
    root = ET.fromstring(archive.read(workbook_part))
    relationships = _relationships(archive, _rels_part(workbook_part))
    for sheet in root.iter():
        if _local(sheet.tag) != "sheet":
            continue
        rel = relationships.get(_attr(sheet, "id") or "")
        if rel is None or not rel[0].endswith("/worksheet"):
            continue
        yield sheet.get("name") or "", _member(workbook_part, rel[1])


def _worksheet_sources(archive: zipfile.ZipFile):
    for sheet_name, part in _worksheet_parts(archive):
        try:
            raw = archive.read(part)
        except KeyError:
            raw = None
        yield sheet_name, raw


def _is_malformed_if(formula: str) -> bool:
    if not formula.startswith("="):
        formula = "=" + formula
    try:
        tokens = Tokenizer(formula).items
    except (TokenizerError, ValueError):
        return False
    # A trailing argument is exactly SEP, operand, CLOSE at the IF's own depth.
    stack = []
    previous = before = None
    for token in tokens:
        if token.type == Token.WSPACE:
            continue
        if token.subtype == Token.OPEN:
            stack.append(token)
        elif token.subtype == Token.CLOSE and stack:
            opening = stack.pop()
            if (opening.type == Token.FUNC and opening.value[:-1].strip().upper() == "IF"
                    and before is not None and before.type == Token.SEP
                    and previous.type == Token.OPERAND and previous.value == _CURLY_PAIR):
                return True
        before, previous = previous, token
    return False


def _cell_key(reference: str) -> tuple[int, int]:
    match = _CELL_RE.fullmatch(reference)
    if match is None:
        return (10**9, 10**9)
    return (int(match.group(2)), column_index_from_string(match.group(1).upper()))


def _formula_cells(raw: bytes):
    """Yield only explicit formula nodes, before any shared-formula expansion.

    Each formula node also carries its owning cell's cached type and value in
    private ``_wqf_*`` attributes.  Shared preflight readers can therefore
    classify a cell from the cache without parsing the worksheet XML again.
    """
    root = ET.fromstring(raw)
    for cell in root.iterfind(".//{*}c"):
        for child in cell:
            if _local(child.tag) == "f":
                cached_value = ""
                for value_node in cell:
                    if _local(value_node.tag) == "v":
                        cached_value = value_node.text or ""
                        break
                child.set("_wqf_cell_type", cell.get("t") or "")
                child.set("_wqf_cell_value", cached_value)
                yield cell.get("r") or "", child
                break


def _may_have_quotes(raw: bytes) -> bool:
    return _CURLY_QUOTE_UTF8 in raw or b"&#" in raw


def _sheet_quote_issues(sheet, formulas):
    hits = [
        ref.upper() for ref, node in formulas
        if node.text and _CURLY_PAIR in node.text and _is_malformed_if(node.text)
    ]
    return [f"{sheet}!{ref}" for ref in sorted(hits, key=_cell_key)]


def scan_quote_issues(path: str | Path) -> list[str]:
    """Return sheet-qualified cells whose real formula has an IF ending in ””."""
    hits = []
    with zipfile.ZipFile(Path(path)) as archive:
        for sheet, raw in _worksheet_sources(archive):
            if raw is not None and _may_have_quotes(raw):
                hits.extend(_sheet_quote_issues(sheet, _formula_cells(raw)))
    return hits
