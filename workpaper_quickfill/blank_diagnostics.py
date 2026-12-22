"""Read-only lookup of Excel errors found in recalculated blank copies."""

from __future__ import annotations

import json
from functools import lru_cache
import re
from pathlib import Path


_ERRORS_FILE = Path(__file__).with_name("blank_errors.json")
_NOT_FOUND = object()
_REGISTRY_CACHE: dict[tuple[str, int, int], dict[str, dict[str, str]]] = {}
_TEMPLATE_KEY = re.compile(r"[0-9a-f]{64}")
_CELL = re.compile(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)")
_MAX_COLUMN = 16384
_MAX_ROW = 1048576
_EXCEL_ERRORS = frozenset(
    {
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#SPILL!",
        "#CALC!",
        "#FIELD!",
        "#BLOCKED!",
        "#UNKNOWN!",
        "#CONNECT!",
        "#BUSY!",
        "#PYTHON!",
        "#GETTING_DATA",
    }
)


def _errors_path() -> Path:
    return _ERRORS_FILE


def _unique_object(pairs: list[tuple[str, object]]) -> dict[str, object]:
    value: dict[str, object] = {}
    for key, item in pairs:
        if key in value:
            raise ValueError(f"blank_errors.json contains duplicate key: {key!r}")
        value[key] = item
    return value


def _read_registry(path: Path) -> object:
    try:
        st = path.stat()
    except FileNotFoundError:
        return _NOT_FOUND
    key = (str(path), st.st_mtime_ns, st.st_size)
    cached = _REGISTRY_CACHE.get(key)
    if cached is not None:
        return cached
    try:
        text = path.read_text("utf-8")
    except FileNotFoundError:
        return _NOT_FOUND
    registry = _parse_registry(text)
    _REGISTRY_CACHE.clear()
    _REGISTRY_CACHE[key] = registry
    return registry


@lru_cache(maxsize=1)
def _parse_registry(text: str) -> dict[str, dict[str, str]]:
    """Reuse validation only when the entire file content is identical."""
    try:
        return _validate_registry(json.loads(text, object_pairs_hook=_unique_object))
    except json.JSONDecodeError as exc:
        raise ValueError(f"blank_errors.json is not valid JSON: {exc}") from exc


def _validate_cell(address: object) -> None:
    if not isinstance(address, str):
        raise ValueError("blank error cell address must be a string")
    sheet, separator, coordinate = address.rpartition("!")
    if not separator or not sheet.strip():
        raise ValueError(f"invalid sheet-qualified cell address: {address!r}")
    if any(ord(character) < 32 or ord(character) == 127 for character in address):
        raise ValueError(f"cell address contains a control character: {address!r}")
    match = _CELL.fullmatch(coordinate)
    if match is None:
        raise ValueError(f"invalid cell coordinate: {address!r}")
    letters, row_text = match.groups()
    column = 0
    for letter in letters.upper():
        column = column * 26 + ord(letter) - 64
    if column > _MAX_COLUMN or int(row_text) > _MAX_ROW:
        raise ValueError(f"cell address is outside Excel worksheet bounds: {address!r}")


def _validate_errors(value: object) -> dict[str, str]:
    if not isinstance(value, dict):
        raise ValueError("blank error entry must be an object mapping cells to errors")
    result: dict[str, str] = {}
    for address, error in value.items():
        _validate_cell(address)
        if not isinstance(error, str) or error not in _EXCEL_ERRORS:
            raise ValueError(f"invalid Excel error value for {address!r}: {error!r}")
        result[address] = error
    return result


def _validate_registry(value: object) -> dict[str, dict[str, str]]:
    if not isinstance(value, dict):
        raise ValueError("blank_errors.json must contain an object")
    result: dict[str, dict[str, str]] = {}
    for key, errors in value.items():
        if not isinstance(key, str) or _TEMPLATE_KEY.fullmatch(key) is None:
            raise ValueError(
                f"template key must be 64 lowercase hexadecimal characters: {key!r}"
            )
        result[key] = _validate_errors(errors)
    return result


def lookup_blank_errors(key: str) -> dict[str, str] | None:
    """Return blank-copy errors for an exact template SHA256.

    A missing registry or unregistered key returns ``None``; a registered
    template with no recalculated errors returns ``{}``.
    """

    if not isinstance(key, str) or _TEMPLATE_KEY.fullmatch(key) is None:
        raise ValueError(
            "template key must be 64 lowercase hexadecimal characters"
        )
    registry = _read_registry(_errors_path())
    if registry is _NOT_FOUND:
        return None
    if key not in registry:
        return None
    return dict(registry[key])
