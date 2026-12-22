"""Read-only location and dependency review of external function calls.

Excel stores add-in function calls in formulas as ``_xll.<name>(...)``.  This
module reads worksheet XML through the workbook relationships, so it sees
formulas that an ordinary workbook load can drop, such as formulas in
non-anchor merged cells and shared formulas in follower cells.  It never
writes the workbook and never resolves, installs or enables an add-in.
"""

from __future__ import annotations

import re
import zipfile
from collections import Counter, defaultdict, deque
from dataclasses import dataclass
from pathlib import Path

from openpyxl.formula.tokenizer import Token, Tokenizer, TokenizerError
from openpyxl.formula.translate import Translator

from .quote_preflight import (
    _formula_cells,
    _may_have_quotes,
    _sheet_quote_issues,
    _worksheet_sources,
)

EXTERNAL_FUNCTION_PREFIX = "_xll."
_MAX_COLUMN = 16384
_MAX_ROW = 1048576
_STANDARD_EXCEL_ERRORS = frozenset({
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
    "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#UNKNOWN!", "#CONNECT!",
    "#BUSY!", "#GETTING_DATA",
})

_CELL = re.compile(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)")
_CELL_RANGE = re.compile(
    r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]*):"
    r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)"
)
_COLUMN_RANGE = re.compile(r"\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})")
_ROW_RANGE = re.compile(r"\$?([1-9][0-9]*):\$?([1-9][0-9]*)")
_FALLBACK_CALL = re.compile(
    r"(_xll\.[A-Za-z_][A-Za-z0-9_.]*)\s*\(", re.IGNORECASE
)


@dataclass(frozen=True)
class _RangeRef:
    sheet: str
    min_col: int
    min_row: int
    max_col: int
    max_row: int


@dataclass(frozen=True)
class _FormulaCell:
    sheet: str
    cell: str
    row: int
    col: int
    functions: tuple[str, ...]
    call_count: int
    references: tuple[_RangeRef, ...]


def _column_number(letters: str) -> int:
    value = 0
    for letter in letters.upper():
        value = value * 26 + ord(letter) - 64
    return value


def _column_letters(number: int) -> str:
    letters = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def _address(row: int, col: int) -> str:
    return f"{_column_letters(col)}{row}"


def _normalize_address(reference: object) -> str | None:
    if not isinstance(reference, str):
        return None
    match = _CELL.fullmatch(reference.strip())
    if match is None:
        return None
    letters, row_text = match.groups()
    row = int(row_text)
    col = _column_number(letters)
    if not 1 <= col <= _MAX_COLUMN or row > _MAX_ROW:
        return None
    return f"{letters.upper()}{row}"


def _address_parts(address: str) -> tuple[int, int] | None:
    match = _CELL.fullmatch(address)
    if match is None:
        return None
    letters, row_text = match.groups()
    return int(row_text), _column_number(letters)


def _translate_shared(
    formula: str, origin: str, destination: str
) -> tuple[str, bool]:
    if not formula:
        return "", True
    source = formula[1:] if formula.startswith("=") else formula
    try:
        translated = Translator("=" + source, origin=origin).translate_formula(
            destination
        )
    except Exception:
        return source, False
    return translated[1:] if translated.startswith("=") else translated, True


def _read_formulas(nodes) -> dict[str, tuple[str, bool]]:
    formulas: dict[str, str] = {}
    masters: dict[str, tuple[str, str]] = {}
    followers: list[tuple[str, str]] = []
    for ref, formula_element in nodes:
        address = _normalize_address(ref)
        if address is None:
            continue
        text = formula_element.text or ""
        if (formula_element.get("t") or "").lower() == "shared":
            si = formula_element.get("si")
            if si is not None and not text:
                followers.append((address, si))
                continue
            if si is not None:
                masters[si] = (address, text)
                formulas[address] = text
                continue
        formulas[address] = text
    result = {address: (formula, True) for address, formula in formulas.items()}
    for address, si in followers:
        master = masters.get(si)
        if master is None:
            continue
        master_address, master_formula = master
        formula, ok = _translate_shared(master_formula, master_address, address)
        result[address] = (formula, ok)
    return result


def _tokenize(formula: str):
    if not formula:
        return []
    text = formula if formula.startswith("=") else "=" + formula
    try:
        return list(Tokenizer(text).items)
    except (TokenizerError, ValueError):
        return None


def _direct_calls(tokens) -> tuple[tuple[str, ...], int]:
    names: list[str] = []
    count = 0
    for token in tokens:
        if token.type != Token.FUNC or token.subtype != Token.OPEN:
            continue
        name = token.value[:-1].strip().lower()
        if name.startswith(EXTERNAL_FUNCTION_PREFIX) and len(name) > len(
            EXTERNAL_FUNCTION_PREFIX
        ):
            count += 1
            if name not in names:
                names.append(name)
    return tuple(names), count


def _mask_literals(formula: str) -> str:
    chars = list(formula)
    index = 0
    while index < len(chars):
        char = chars[index]
        if char == '"':
            chars[index] = " "
            index += 1
            while index < len(chars):
                if chars[index] == '"':
                    if index + 1 < len(chars) and chars[index + 1] == '"':
                        chars[index] = chars[index + 1] = " "
                        index += 2
                        continue
                    chars[index] = " "
                    index += 1
                    break
                chars[index] = " "
                index += 1
        elif char == "'":
            chars[index] = " "
            index += 1
            while index < len(chars):
                if chars[index] == "'":
                    if index + 1 < len(chars) and chars[index + 1] == "'":
                        chars[index] = chars[index + 1] = " "
                        index += 2
                        continue
                    chars[index] = " "
                    index += 1
                    break
                chars[index] = " "
                index += 1
        else:
            index += 1
    return "".join(chars)


def _has_broken_reference(formula: str) -> bool:
    return "#" in formula and "#REF!" in _mask_literals(formula).upper()


def _fallback_direct_calls(formula: str) -> tuple[tuple[str, ...], int]:
    names: list[str] = []
    count = 0
    for match in _FALLBACK_CALL.finditer(_mask_literals(formula)):
        name = match.group(1).lower()
        count += 1
        if name not in names:
            names.append(name)
    return tuple(names), count


def _split_reference(token: str) -> tuple[str, str] | None:
    if token.startswith("'"):
        chars: list[str] = []
        index = 1
        while index < len(token):
            char = token[index]
            if char == "'":
                if index + 1 < len(token) and token[index + 1] == "'":
                    chars.append("'")
                    index += 2
                    continue
                if index + 1 < len(token) and token[index + 1] == "!":
                    return "".join(chars), token[index + 2 :]
                return None
            chars.append(char)
            index += 1
        return None
    if "!" in token:
        sheet, _, coordinate = token.partition("!")
        return sheet, coordinate
    return "", token


def _parse_coordinate(text: str) -> tuple[int, int, int, int] | None:
    text = text.strip()
    match = _CELL_RANGE.fullmatch(text)
    if match is not None:
        first_col_text, first_row_text, second_col_text, second_row_text = match.groups()
        first_col = _column_number(first_col_text)
        second_col = _column_number(second_col_text)
        first_row = int(first_row_text)
        second_row = int(second_row_text)
        if (
            max(first_col, second_col) > _MAX_COLUMN
            or max(first_row, second_row) > _MAX_ROW
        ):
            return None
        return (
            min(first_col, second_col),
            min(first_row, second_row),
            max(first_col, second_col),
            max(first_row, second_row),
        )
    match = _CELL.fullmatch(text)
    if match is not None:
        letters, row_text = match.groups()
        col = _column_number(letters)
        row = int(row_text)
        if col > _MAX_COLUMN or row > _MAX_ROW:
            return None
        return col, row, col, row
    match = _COLUMN_RANGE.fullmatch(text)
    if match is not None:
        first_col = _column_number(match.group(1))
        second_col = _column_number(match.group(2))
        if max(first_col, second_col) > _MAX_COLUMN:
            return None
        return min(first_col, second_col), 1, max(first_col, second_col), _MAX_ROW
    match = _ROW_RANGE.fullmatch(text)
    if match is not None:
        first_row = int(match.group(1))
        second_row = int(match.group(2))
        if max(first_row, second_row) > _MAX_ROW:
            return None
        return 1, min(first_row, second_row), _MAX_COLUMN, max(first_row, second_row)
    return None


def _parse_reference(
    token: str, current_sheet: str, sheet_lookup: dict[str, str]
) -> _RangeRef | None:
    parts = _split_reference(token)
    if parts is None:
        return None
    sheet_token, coordinate = parts
    if sheet_token:
        if any(character in sheet_token for character in "[]:"):
            return None
        sheet = sheet_lookup.get(sheet_token.casefold())
        if sheet is None:
            return None
    else:
        sheet = current_sheet
    bounds = _parse_coordinate(coordinate)
    if bounds is None:
        return None
    min_col, min_row, max_col, max_row = bounds
    return _RangeRef(sheet, min_col, min_row, max_col, max_row)


def _references(tokens, current_sheet: str, sheet_lookup: dict[str, str]):
    references: list[_RangeRef] = []
    for token in tokens:
        if token.type != Token.OPERAND or token.subtype != Token.RANGE:
            continue
        reference = _parse_reference(token.value, current_sheet, sheet_lookup)
        if reference is not None:
            references.append(reference)
    return tuple(references)


def _format_error_entry(sheet: str, cell: str, error: str) -> dict[str, str]:
    return {"sheet": sheet, "cell": cell, "error": error}


def _sort_key(
    sheet: str, cell: str, sheet_index: dict[str, int], default_index: int
) -> tuple[int, int, int, str, str]:
    parts = _address_parts(cell)
    row, col = parts if parts is not None else (10**9, 10**9)
    return sheet_index.get(sheet, default_index), row, col, sheet, cell


def _cell_sort_key(
    cell: _FormulaCell, sheet_index: dict[str, int], default_index: int
) -> tuple[int, int, int, str, str]:
    return (
        sheet_index.get(cell.sheet, default_index),
        cell.row,
        cell.col,
        cell.sheet,
        cell.cell,
    )


def _precedents(
    reference: _RangeRef,
    cells_by_sheet: dict[str, dict[str, _FormulaCell]],
    by_row: dict[tuple[str, int], list[_FormulaCell]],
    by_col: dict[tuple[str, int], list[_FormulaCell]],
    ordered_cells: dict[str, list[_FormulaCell]],
):
    sheet_cells = cells_by_sheet.get(reference.sheet)
    if not sheet_cells:
        return
    if reference.min_row == reference.max_row and reference.min_col == reference.max_col:
        cell = sheet_cells.get(_address(reference.min_row, reference.min_col))
        if cell is not None:
            yield cell
        return
    total = len(sheet_cells)
    height = reference.max_row - reference.min_row + 1
    width = reference.max_col - reference.min_col + 1
    if height <= total and height <= width:
        for row in range(reference.min_row, reference.max_row + 1):
            for cell in by_row.get((reference.sheet, row), ()):
                if reference.min_col <= cell.col <= reference.max_col:
                    yield cell
    elif width <= total:
        for col in range(reference.min_col, reference.max_col + 1):
            for cell in by_col.get((reference.sheet, col), ()):
                if reference.min_row <= cell.row <= reference.max_row:
                    yield cell
    else:
        for cell in ordered_cells.get(reference.sheet, ()):
            if (
                reference.min_row <= cell.row <= reference.max_row
                and reference.min_col <= cell.col <= reference.max_col
            ):
                yield cell


def _dependents(
    cells: list[_FormulaCell],
    sheet_order: list[str],
    cells_by_sheet: dict[str, dict[str, _FormulaCell]],
) -> dict[tuple[str, str], set[tuple[str, str]]]:
    by_row: dict[tuple[str, int], list[_FormulaCell]] = defaultdict(list)
    by_col: dict[tuple[str, int], list[_FormulaCell]] = defaultdict(list)
    ordered: dict[str, list[_FormulaCell]] = {name: [] for name in sheet_order}
    for cell in cells:
        by_row[(cell.sheet, cell.row)].append(cell)
        by_col[(cell.sheet, cell.col)].append(cell)
        ordered.setdefault(cell.sheet, []).append(cell)
    dependents: dict[tuple[str, str], set[tuple[str, str]]] = defaultdict(set)
    for cell in cells:
        for reference in cell.references:
            for precedent in _precedents(
                reference, cells_by_sheet, by_row, by_col, ordered
            ):
                key = (precedent.sheet, precedent.cell)
                if key == (cell.sheet, cell.cell):
                    continue
                dependents[key].add((cell.sheet, cell.cell))
    return dependents


def _formula_address_index(formulas):
    """Index one sheet's formula addresses with the same range semantics as
    ``_precedents`` without tokenising every formula on that sheet."""

    addresses: dict[str, tuple[int, int]] = {}
    by_row: dict[int, list[tuple[str, int]]] = defaultdict(list)
    by_col: dict[int, list[tuple[str, int]]] = defaultdict(list)
    ordered: list[tuple[str, int, int]] = []
    for address in formulas:
        parts = _address_parts(address)
        if parts is None:
            continue
        row, col = parts
        addresses[address] = (row, col)
        by_row[row].append((address, col))
        by_col[col].append((address, row))
        ordered.append((address, row, col))
    return addresses, by_row, by_col, ordered


def _addresses_in_range(reference: _RangeRef, index):
    """Yield formula addresses inside ``reference`` using the old index strategy."""

    addresses, by_row, by_col, ordered = index
    if reference.min_row == reference.max_row and reference.min_col == reference.max_col:
        address = _address(reference.min_row, reference.min_col)
        if address in addresses:
            yield address
        return
    total = len(addresses)
    height = reference.max_row - reference.min_row + 1
    width = reference.max_col - reference.min_col + 1
    if height <= total and height <= width:
        for row in range(reference.min_row, reference.max_row + 1):
            for address, col in by_row.get(row, ()):
                if reference.min_col <= col <= reference.max_col:
                    yield address
    elif width <= total:
        for col in range(reference.min_col, reference.max_col + 1):
            for address, row in by_col.get(col, ()):
                if reference.min_row <= row <= reference.max_row:
                    yield address
    else:
        for address, row, col in ordered:
            if (
                reference.min_row <= row <= reference.max_row
                and reference.min_col <= col <= reference.max_col
            ):
                yield address


def _detail_sink(broken_ref_details):
    """Validate ``broken_ref_details`` and return an add(location, actual) hook."""

    if broken_ref_details is None:
        return None
    if isinstance(broken_ref_details, dict):
        actual = broken_ref_details.setdefault("actualErrorLocations", [])
        latent = broken_ref_details.setdefault("latentLocations", [])
        if not isinstance(actual, list) or not isinstance(latent, list):
            raise TypeError(
                "broken_ref_details actualErrorLocations/latentLocations must be lists"
            )
        seen = {item for item in (*actual, *latent) if isinstance(item, str)}

        def add(location, actual_error):
            if location in seen:
                return
            (actual if actual_error else latent).append(location)
            seen.add(location)

        return add
    if isinstance(broken_ref_details, list):
        seen = set()
        for item in broken_ref_details:
            if isinstance(item, str):
                seen.add(item)
            elif isinstance(item, dict) and isinstance(item.get("location"), str):
                seen.add(item["location"])

        def add(location, actual_error):
            if location in seen:
                return
            broken_ref_details.append({
                "location": location,
                "classification": "actualError" if actual_error else "latent",
            })
            seen.add(location)

        return add
    raise TypeError("broken_ref_details must be a dict or a list")


def _scan_sources(
    sources,
    blank_errors,
    *,
    include_quotes,
    broken_refs=None,
    broken_ref_details=None,
):
    quotes = []
    sheet_order = [name for name, _ in sources]
    sheet_lookup: dict[str, str] = {}
    for name, _ in sources:
        sheet_lookup.setdefault(name.casefold(), name)
    errors: dict[tuple[str, str], object] | None = None
    if blank_errors is not None:
        errors = {}
        for address, error in blank_errors.items():
            sheet, separator, coordinate = address.rpartition("!")
            if not separator:
                continue
            normalized = _normalize_address(coordinate)
            if normalized is None:
                continue
            canonical_sheet = sheet_lookup.get(sheet.casefold(), sheet)
            errors[(canonical_sheet, normalized)] = error

    raw_by_sheet: dict[str, bytes | None] = {}
    for sheet_name, raw in sources:
        raw_by_sheet[sheet_name] = raw
    nodes_cache: dict[str, list] = {}
    formulas_cache: dict[str, dict[str, tuple[str, bool]]] = {}
    node_cache: dict[tuple[str, str], _FormulaCell | None] = {}

    def sheet_nodes(sheet_name: str):
        if sheet_name not in nodes_cache:
            raw = raw_by_sheet.get(sheet_name)
            nodes_cache[sheet_name] = (
                list(_formula_cells(raw)) if raw is not None else []
            )
        return nodes_cache[sheet_name]

    def sheet_formulas(sheet_name: str) -> dict[str, tuple[str, bool]]:
        if sheet_name not in formulas_cache:
            formulas_cache[sheet_name] = _read_formulas(sheet_nodes(sheet_name))
        return formulas_cache[sheet_name]

    def formula_node(sheet_name: str, address: str) -> _FormulaCell | None:
        key = (sheet_name, address)
        if key in node_cache:
            return node_cache[key]
        formulas = sheet_formulas(sheet_name)
        item = formulas.get(address)
        if item is None:
            node_cache[key] = None
            return None
        formula, references_ok = item
        tokens = _tokenize(formula)
        if tokens is None:
            functions, call_count = _fallback_direct_calls(formula)
            references = ()
        else:
            functions, call_count = _direct_calls(tokens)
            references = (
                _references(tokens, sheet_name, sheet_lookup)
                if references_ok
                else ()
            )
        parts = _address_parts(address)
        if parts is None:
            node_cache[key] = None
            return None
        row, col = parts
        cell = _FormulaCell(
            sheet_name,
            address,
            row,
            col,
            functions,
            call_count,
            references,
        )
        node_cache[key] = cell
        return cell

    candidate_cells: list[_FormulaCell] = []
    seen_refs = set(broken_refs or ())
    detail_sink = _detail_sink(broken_ref_details)
    has_external = any(raw and b"_xll" in raw.lower() for _, raw in sources)
    for sheet_name, raw in sources:
        if raw is None:
            continue
        check_quotes = include_quotes and _may_have_quotes(raw)
        wants_broken = broken_refs is not None or detail_sink is not None
        check_broken = (
            wants_broken
            and b"#" in raw
            and (b"&#" in raw or b"#REF!" in raw.upper())
        )
        # A formula can contain ``_xll`` literally, or encode a character with
        # an XML numeric reference.  Never parse a sheet that cannot contribute
        # to any requested preflight.
        sheet_may_external = has_external and (
            b"_xll" in raw.lower() or b"&#" in raw
        )
        if not sheet_may_external and not check_quotes and not check_broken:
            continue
        nodes = sheet_nodes(sheet_name)
        if check_quotes:
            quotes.extend(_sheet_quote_issues(sheet_name, nodes))
        if not sheet_may_external and not check_broken:
            continue
        formulas = sheet_formulas(sheet_name)
        if check_broken:
            cached: dict[str, tuple[str, str]] = {}
            if detail_sink is not None:
                for ref, node in nodes:
                    address = _normalize_address(ref)
                    if address is not None:
                        cached[address] = (
                            (node.get("_wqf_cell_type") or "").lower(),
                            (node.get("_wqf_cell_value") or "").strip().upper(),
                        )
            hits = [
                addr for addr, (text, _) in formulas.items()
                if _has_broken_reference(text)
            ]
            for addr in sorted(hits, key=_address_parts):
                location = f"{sheet_name}!{addr}"
                if broken_refs is not None and location not in seen_refs:
                    broken_refs.append(location)
                    seen_refs.add(location)
                if detail_sink is not None:
                    cell_type, cell_value = cached.get(addr, ("", ""))
                    cached_error = (
                        cell_type == "e" and cell_value in _STANDARD_EXCEL_ERRORS
                    )
                    actual = cached_error or (
                        errors is not None and (sheet_name, addr) in errors
                    )
                    detail_sink(location, actual)
        if not sheet_may_external:
            continue
        # Only formulas that actually contain ``_xll`` can be direct calls.
        # The graph nodes needed later are materialised lazily on demand.
        for address, (formula, references_ok) in formulas.items():
            if "_xll" not in formula.lower():
                continue
            tokens = _tokenize(formula)
            if tokens is None:
                functions, call_count = _fallback_direct_calls(formula)
                references = ()
            else:
                functions, call_count = _direct_calls(tokens)
                references = (
                    _references(tokens, sheet_name, sheet_lookup)
                    if references_ok
                    else ()
                )
            parts = _address_parts(address)
            if parts is None:
                continue
            row, col = parts
            cell = _FormulaCell(
                sheet_name,
                address,
                row,
                col,
                functions,
                call_count,
                references,
            )
            node_cache[(sheet_name, address)] = cell
            candidate_cells.append(cell)

    sheet_index = {name: index for index, name in enumerate(sheet_order)}
    default_index = len(sheet_order)
    ordered_cells = sorted(
        candidate_cells,
        key=lambda cell: _cell_sort_key(cell, sheet_index, default_index),
    )

    calls = []
    direct_cells: list[_FormulaCell] = []
    function_counts: Counter[str] = Counter()
    for cell in ordered_cells:
        if not cell.functions:
            continue
        direct_cells.append(cell)
        for name in cell.functions:
            function_counts[name] += 1
        error = errors.get((cell.sheet, cell.cell)) if errors is not None else None
        calls.append(
            {
                "sheet": cell.sheet,
                "cell": cell.cell,
                "functions": list(cell.functions),
                "callCount": cell.call_count,
                "blankRecalcError": error,
            }
        )
    function_cell_counts = {
        name: count
        for name, count in sorted(
            function_counts.items(), key=lambda item: (-item[1], item[0])
        )
    }

    classification = None
    if errors is not None:
        root_cells = [
            cell for cell in direct_cells if (cell.sheet, cell.cell) in errors
        ]
        roots = {(cell.sheet, cell.cell) for cell in root_cells}
        upstream_roots: dict[tuple[str, str], set[tuple[str, str]]] = defaultdict(set)
        if roots:
            candidate_errors = set(errors) - roots
            if candidate_errors:
                address_indexes: dict[str, tuple] = {}

                def address_index(sheet_name: str):
                    if sheet_name not in address_indexes:
                        address_indexes[sheet_name] = _formula_address_index(
                            sheet_formulas(sheet_name)
                        )
                    return address_indexes[sheet_name]

                # Reverse reachability (Step 2).  The visited set is a cone of
                # formula cells that can reach a candidate error.  Expanding
                # through a root is required: another root may reach the
                # candidate only through that root, and the forward pass must
                # still see the intermediate nodes on such a path.
                cone: set[tuple[str, str]] = set()
                expanded: set[tuple[str, str]] = set()
                reverse_queue: deque[tuple[str, str]] = deque()
                for key in candidate_errors:
                    if formula_node(*key) is None or key in expanded:
                        continue
                    expanded.add(key)
                    if key not in roots:
                        cone.add(key)
                    reverse_queue.append(key)
                while reverse_queue:
                    current = reverse_queue.popleft()
                    node = formula_node(*current)
                    if node is None:
                        continue
                    for reference in node.references:
                        for address in _addresses_in_range(
                            reference, address_index(reference.sheet)
                        ):
                            precedent = (reference.sheet, address)
                            if precedent == current or precedent in expanded:
                                continue
                            if formula_node(*precedent) is None:
                                continue
                            expanded.add(precedent)
                            if precedent not in roots:
                                cone.add(precedent)
                            reverse_queue.append(precedent)

                # Forward reachability on the tiny induced subgraph
                # cone ∪ roots (Step 3).  This is equivalent to the old full
                # -workbook traversal for every path between a root and a
                # candidate error.
                if cone:
                    nodes = cone | roots
                    adjacency: dict[
                        tuple[str, str], set[tuple[str, str]]
                    ] = defaultdict(set)
                    for key in nodes:
                        node = formula_node(*key)
                        if node is None:
                            continue
                        for reference in node.references:
                            for address in _addresses_in_range(
                                reference, address_index(reference.sheet)
                            ):
                                precedent = (reference.sheet, address)
                                if precedent == key or precedent not in nodes:
                                    continue
                                adjacency[precedent].add(key)
                    for root in sorted(
                        roots,
                        key=lambda key: _sort_key(
                            key[0], key[1], sheet_index, default_index
                        ),
                    ):
                        visited = {root}
                        queue = deque([root])
                        while queue:
                            current = queue.popleft()
                            for dependent in adjacency.get(current, ()):
                                if dependent in visited:
                                    continue
                                visited.add(dependent)
                                if dependent in errors and dependent not in roots:
                                    upstream_roots[dependent].add(root)
                                queue.append(dependent)

        direct_entries = []
        for cell in root_cells:
            entry = _format_error_entry(
                cell.sheet, cell.cell, errors[(cell.sheet, cell.cell)]
            )
            entry["functions"] = list(cell.functions)
            direct_entries.append(entry)

        possible_upstream = []
        unknown_cause = []
        for (sheet, cell), error in sorted(
            errors.items(),
            key=lambda item: _sort_key(
                item[0][0], item[0][1], sheet_index, default_index
            ),
        ):
            key = (sheet, cell)
            if key in roots:
                continue
            if key in upstream_roots:
                entry = _format_error_entry(sheet, cell, error)
                entry["rootDirectCalls"] = [
                    {"sheet": root[0], "cell": root[1]}
                    for root in sorted(
                        upstream_roots[key],
                        key=lambda item: _sort_key(
                            item[0], item[1], sheet_index, default_index
                        ),
                    )
                ]
                possible_upstream.append(entry)
            else:
                unknown_cause.append(_format_error_entry(sheet, cell, error))
        classification = {
            "directCall": direct_entries,
            "possibleUpstream": possible_upstream,
            "unknownCause": unknown_cause,
        }

    return quotes, {
        "functionPrefix": EXTERNAL_FUNCTION_PREFIX,
        "calls": calls,
        "functionCellCounts": function_cell_counts,
        "errorClassification": classification,
    }


def scan_external_functions(path: str | Path, blank_errors=None) -> dict:
    """Locate ``_xll.*`` worksheet-formula calls and review known recalc errors.

    ``blank_errors`` is the existing ``{sheet!cell: error}`` evidence.  ``None``
    means no evidence exists; ``{}`` means the copy was recalculated with zero
    errors.  The function only reads the workbook; it never changes it.
    """

    with zipfile.ZipFile(Path(path)) as archive:
        sources = list(_worksheet_sources(archive))
    return _scan_sources(sources, blank_errors, include_quotes=False)[1]


def scan_preflights(
    path: str | Path,
    blank_errors=None,
    *,
    broken_refs=None,
    broken_ref_details=None,
) -> tuple[list[str], dict]:
    """Run the quote and external-function preflights from one ZIP read.

    When ``broken_refs`` is a list, append worksheet-ordered locations of
    formulas that contain a real ``#REF!`` reference.

    ``broken_ref_details`` optionally classifies those same locations in the
    same worksheet pass.  Pass a dict to fill its ``actualErrorLocations`` and
    ``latentLocations`` lists (the keys are created when absent), or a list to
    append ``{"location": ..., "classification": "actualError" | "latent"}``
    records.  A location is actual when the cell cache is an Excel error
    (``t="e"`` with a standard error token) or when it appears in
    ``blank_errors``; every other broken-reference cell is latent.  Existing
    entries are preserved and locations are never duplicated or placed in both
    lists.
    """

    with zipfile.ZipFile(Path(path)) as archive:
        sources = list(_worksheet_sources(archive))
    return _scan_sources(
        sources,
        blank_errors,
        include_quotes=True,
        broken_refs=broken_refs,
        broken_ref_details=broken_ref_details,
    )
