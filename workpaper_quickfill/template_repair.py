"""Surgical XML repair engine for 2024 audit workpaper templates.

Reuses the byte-level ZIP/XML helpers of ``quote_repair`` so controlled
template fixes (curly quotes, broken #REF! links, merged-slave ghost formulas,
VLOOKUP column-index fixes, and verified truncated SUM ranges) can be applied
to new working copies without re-serializing styles, merges, validations, or
macros, and without ever modifying the original template.
"""

from __future__ import annotations

import hashlib
import re
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Mapping, Sequence
from xml.etree import ElementTree as ET

from .errors import _fail
from .quote_repair import (
    _F_TAG_RE,
    _VALUE_TAG_RE,
    _analyze_workbook,
    _clone_zip_info,
    _find_cell_spans,
    _formula_nodes,
    _rewrite_cell,
    _set_full_calc_on_load,
    _validate_repaired_formula,
    _workbook_part,
    _worksheet_parts,
)
from .runner import publish_staged_file


_REMOVE_CELL_TYPE_RE = re.compile(
    rb"""\s+t\s*=\s*(?:"(?:e|str|b|n|inlineStr)"|'(?:e|str|b|n|inlineStr)')""",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class CellFormulaPatch:
    """One verified cell-level formula edit on a worksheet."""

    sheet: str
    cell: str
    action: str  # "replace_formula" | "remove_formula"
    kind: str    # e.g. "curly_quote", "broken_ref", "ghost_formula", "vlookup_col", "sum_range"
    expected_before: str
    after: str | None = None

    @property
    def location(self) -> str:
        return f"{self.sheet}!{self.cell}"


def _norm_formula(formula: str) -> str:
    return formula[1:] if formula.startswith("=") else formula


def _remove_formula_from_cell(cell: bytes, open_end: int, close_start: int, location: str) -> bytes:
    opening = _REMOVE_CELL_TYPE_RE.sub(b"", cell[:open_end], count=1)
    body = _VALUE_TAG_RE.sub(b"", cell[open_end:close_start])
    closing = cell[close_start:]

    for fm in _F_TAG_RE.finditer(body):
        attrs = fm.group("attrs") or b""
        if attrs.rstrip().endswith(b"/"):
            new_body = body[: fm.start()] + body[fm.end() :]
            return opening + new_body + closing
        prefix = fm.group("prefix") or b""
        close_re = re.compile(rb"</" + re.escape(prefix) + rb"f\s*>")
        cm = close_re.search(body, fm.end())
        if cm is None:
            continue
        new_body = body[: fm.start()] + body[cm.end() :]
        return opening + new_body + closing
    _fail("template_repair_formula_missing", f"未找到可清除的公式节点：{location}")
    return cell


def _surgical_patch_worksheet(
    xml_bytes: bytes,
    patches_by_cell: Mapping[str, CellFormulaPatch],
    sheet_name: str,
) -> bytes:
    """Apply verified formula replacements/removals to one worksheet XML."""
    edits: list[tuple[int, int, bytes]] = []
    for coord, patch in patches_by_cell.items():
        spans = _find_cell_spans(xml_bytes, coord)
        if len(spans) != 1:
            _fail(
                "template_repair_cell_ambiguous",
                f"工作表 {sheet_name} 中未唯一找到目标格 {coord}（命中 {len(spans)} 次）。",
            )
        start, end, abs_open_end, abs_close_start = spans[0]
        cell_bytes = xml_bytes[start:end]
        open_end = abs_open_end - start
        close_start = abs_close_start - start

        # Verify current formula text matches expected_before before mutating.
        try:
            elem = ET.fromstring(cell_bytes)
        except ET.ParseError as exc:
            _fail("template_repair_xml_invalid", f"目标格 XML 解析失败 {patch.location}：{exc}")
            return xml_bytes
        cur_f = None
        for child in elem:
            if child.tag.rsplit("}", 1)[-1] == "f":
                cur_f = child.text or ""
                break
        if cur_f is None or _norm_formula(cur_f) != _norm_formula(patch.expected_before):
            _fail(
                "template_repair_before_mismatch",
                f"目标格 {patch.location} 当前公式与预期不一致，拒绝盲改。",
            )

        if patch.action == "remove_formula":
            rebuilt = _remove_formula_from_cell(cell_bytes, open_end, close_start, patch.location)
        elif patch.action == "replace_formula":
            if patch.after is None:
                _fail("template_repair_invalid", f"replace_formula 缺少目标公式：{patch.location}")
            after_text = _norm_formula(patch.after)
            _validate_repaired_formula(after_text)
            if "#REF!" in after_text.upper():
                _fail("template_repair_invalid", f"目标公式仍含 #REF!：{patch.location}")
            rebuilt = _rewrite_cell(cell_bytes, open_end, close_start, after_text)
        else:
            _fail("template_repair_invalid", f"不支持的修复动作 {patch.action!r}：{patch.location}")
            return xml_bytes
        edits.append((start, end, rebuilt))

    edits.sort(key=lambda item: item[0], reverse=True)
    buf = bytearray(xml_bytes)
    for start, end, replacement in edits:
        buf[start:end] = replacement
    out_bytes = bytes(buf)
    try:
        ET.fromstring(out_bytes)
    except ET.ParseError as exc:
        _fail("template_repair_xml_invalid", f"修复后工作表 {sheet_name} XML 校验失败：{exc}")
    return out_bytes


def _sheet_ids_from_workbook(wb_xml: bytes) -> dict[str, str]:
    root = ET.fromstring(wb_xml)
    ids: dict[str, str] = {}
    for elem in root.iter():
        if elem.tag.rsplit("}", 1)[-1] == "sheet":
            name = elem.attrib.get("name")
            sid = elem.attrib.get("sheetId")
            if name and sid:
                ids[name] = sid
    return ids


def _prune_calc_chain(calc_xml: bytes, removed: set[tuple[str, str]]) -> bytes:
    """Remove deleted formula cells from xl/calcChain.xml so Excel COM opens cleanly."""
    if not removed:
        return calc_xml
    ET.register_namespace("", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    root = ET.fromstring(calc_xml)
    cur_i: str | None = None
    kept = []
    carry_i: str | None = None
    for child in list(root):
        if "i" in child.attrib:
            cur_i = child.attrib["i"]
            carry_i = None
        coord = (child.attrib.get("r") or "").upper()
        if cur_i is not None and (cur_i, coord) in removed:
            if "i" in child.attrib:
                carry_i = cur_i
            continue
        if carry_i is not None and "i" not in child.attrib:
            child.attrib["i"] = carry_i
            carry_i = None
        kept.append(child)
    root[:] = kept
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _verify_staged_workbook(
    *,
    original_path: Path,
    staged_path: Path,
    original_sha256: str,
    patches_by_part: Mapping[str, Mapping[str, CellFormulaPatch]],
    wb_part: str,
    extra_changed_parts: set[str] | None = None,
) -> None:
    """Byte-level ZIP integrity and formula preservation self-check."""
    if hashlib.sha256(original_path.read_bytes()).hexdigest() != original_sha256:
        _fail("template_repair_source_changed", "修复期间原始模板字节发生变化。")
    changed_parts = set(patches_by_part.keys()) | {wb_part} | (extra_changed_parts or set())
    with zipfile.ZipFile(original_path, "r") as z_orig, zipfile.ZipFile(staged_path, "r") as z_new:
        orig_infos = z_orig.infolist()
        new_infos = z_new.infolist()
        if [i.filename for i in orig_infos] != [i.filename for i in new_infos]:
            _fail("template_repair_zip_mismatch", "修复后 ZIP 条目清单变化。")
        for oinfo, ninfo in zip(orig_infos, new_infos):
            if oinfo.filename not in changed_parts:
                if oinfo.CRC != ninfo.CRC or oinfo.file_size != ninfo.file_size:
                    _fail(
                        "template_repair_unexpected_mutation",
                        f"非目标条目被修改：{oinfo.filename}",
                    )
        wb_root = ET.fromstring(z_new.read(wb_part))
        calc_pr = None
        for elem in wb_root.iter():
            if elem.tag.rsplit("}", 1)[-1] == "calcPr":
                calc_pr = elem
                break
        if calc_pr is None or calc_pr.attrib.get("fullCalcOnLoad") != "1":
            _fail("template_repair_calcpr_missing", "修复后缺少 fullCalcOnLoad=1。")

        for part_path, cell_map in patches_by_part.items():
            orig_f = dict(_formula_nodes(z_orig.read(part_path)))
            new_f = dict(_formula_nodes(z_new.read(part_path)))
            for coord, patch in cell_map.items():
                if patch.action == "remove_formula":
                    if coord in new_f:
                        _fail("template_repair_verify_failed", f"未成功清除公式：{patch.location}")
                else:
                    want = _norm_formula(patch.after or "")
                    if new_f.get(coord) != want:
                        _fail("template_repair_verify_failed", f"替换后公式不符：{patch.location}")
            untouched_orig = {k: v for k, v in orig_f.items() if k not in cell_map}
            untouched_new = {k: v for k, v in new_f.items() if k not in cell_map}
            if untouched_orig != untouched_new:
                _fail("template_repair_verify_failed", f"非目标公式发生变化：{part_path}")


def repair_template_copy(
    *,
    template: str | Path,
    out: str | Path,
    patches: Sequence[CellFormulaPatch] = (),
    include_curly_quotes: bool = True,
    overwrite: bool = False,
) -> dict[str, Any]:
    """Create a surgically repaired working copy without touching the original template."""
    src = Path(template).expanduser().resolve()
    dst = Path(out).expanduser().resolve()
    if not src.is_file():
        _fail("template_repair_missing", "原始模板不存在。")
    if src == dst:
        _fail("template_repair_same_path", "输出路径不得与原始模板相同。")
    if dst.exists() and not overwrite:
        _fail("template_repair_exists", "目标副本已存在；传 overwrite=True 允许覆盖。")

    orig_sha = hashlib.sha256(src.read_bytes()).hexdigest()
    all_patches: list[CellFormulaPatch] = list(patches)
    explicit_keys = {(p.sheet, p.cell.upper()) for p in all_patches}

    with zipfile.ZipFile(src, "r") as zf:
        wb_part = _workbook_part(zf)
        sheet_parts = _worksheet_parts(zf, wb_part)
        if include_curly_quotes:
            _, _, quote_repairs, _, _, _ = _analyze_workbook(zf)
            for item in quote_repairs:
                key = (item["sheet"], item["cell"].upper())
                if key not in explicit_keys:
                    all_patches.append(
                        CellFormulaPatch(
                            sheet=item["sheet"],
                            cell=item["cell"].upper(),
                            action="replace_formula",
                            kind="curly_quote",
                            expected_before=item["before"],
                            after=item["after"],
                        )
                    )
                    explicit_keys.add(key)

        if not all_patches:
            return {
                "passed": True,
                "changed": False,
                "originalSha256": orig_sha,
                "repairedSha256": orig_sha,
                "repairKinds": [],
                "repairedFormulaLocations": [],
                "removedFormulaLocations": [],
                "patchCount": 0,
            }

        part_by_sheet = {name: part for name, part in sheet_parts}
        patches_by_part: dict[str, dict[str, CellFormulaPatch]] = {}
        part_to_sheet: dict[str, str] = {}
        for patch in all_patches:
            part = part_by_sheet.get(patch.sheet)
            if part is None:
                _fail("template_repair_sheet_missing", f"模板缺少工作表：{patch.sheet}")
            coord = patch.cell.upper()
            part_map = patches_by_part.setdefault(part, {})
            if coord in part_map:
                _fail("template_repair_duplicate_target", f"重复修补同一单元格：{patch.location}")
            part_map[coord] = patch
            part_to_sheet[part] = patch.sheet

        replacements: dict[str, bytes] = {}
        for part_path, cell_map in patches_by_part.items():
            replacements[part_path] = _surgical_patch_worksheet(
                zf.read(part_path), cell_map, part_to_sheet[part_path]
            )
        wb_bytes = zf.read(wb_part)
        replacements[wb_part] = _set_full_calc_on_load(wb_bytes)

        extra_changed: set[str] = set()
        removed_patches = [p for p in all_patches if p.action == "remove_formula"]
        if removed_patches and "xl/calcChain.xml" in zf.namelist():
            sheet_ids = _sheet_ids_from_workbook(wb_bytes)
            removed_keys = {
                (sheet_ids[p.sheet], p.cell.upper())
                for p in removed_patches
                if p.sheet in sheet_ids
            }
            if removed_keys:
                replacements["xl/calcChain.xml"] = _prune_calc_chain(
                    zf.read("xl/calcChain.xml"), removed_keys
                )
                extra_changed.add("xl/calcChain.xml")

        dst.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=dst.parent, prefix=".tpl-repair-") as tmp_dir:
            staged = Path(tmp_dir) / dst.name
            with zipfile.ZipFile(staged, "w") as out_zf:
                for info in zf.infolist():
                    payload = replacements.get(info.filename, zf.read(info.filename))
                    out_zf.writestr(_clone_zip_info(info), payload)

            _verify_staged_workbook(
                original_path=src,
                staged_path=staged,
                original_sha256=orig_sha,
                patches_by_part=patches_by_part,
                wb_part=wb_part,
                extra_changed_parts=extra_changed,
            )
            repaired_sha = hashlib.sha256(staged.read_bytes()).hexdigest()
            publish_staged_file(staged, dst, overwrite=overwrite)

    repaired_locs = sorted(p.location for p in all_patches if p.action == "replace_formula")
    removed_locs = sorted(p.location for p in all_patches if p.action == "remove_formula")
    kinds = sorted({p.kind for p in all_patches})
    return {
        "passed": True,
        "changed": True,
        "originalSha256": orig_sha,
        "repairedSha256": repaired_sha,
        "repairKinds": kinds,
        "repairedFormulaLocations": repaired_locs,
        "removedFormulaLocations": removed_locs,
        "patchCount": len(all_patches),
    }
