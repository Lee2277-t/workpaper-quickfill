"""Zero-manifest automatic workpaper discovery, mapping, filling, and reporting.

Users supply client ledger workbook(s) and an output directory (plus optional
subject codes). This module discovers balance/journal sheets, resolves the best
verified template copy (preferring byte-verified repaired copies over originals),
generates temporary profiles in memory/tempdir, optionally attaches verified
pure-``_xll.*`` signoffs when ``--signoff-xll`` is explicitly enabled, executes
``fill_excel_batch``, and prints a concise red/yellow/green summary.

Never modifies original templates or client ledgers, and never silently guesses
ambiguous rows or drops rows on capacity overflow.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import tempfile
import zipfile
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Any, Mapping, Sequence

from . import subjects
from .batch_fill import fill_excel_batch
from .batch_source import BatchLedgers
from .errors import _FillError
from .quote_repair import _formula_nodes, _workbook_part, _worksheet_parts
from .subjects import require


# Explicit CAS 4-digit account prefix -> 2024 workpaper subject code.
BALANCE_CAS_TO_SUBJECT: dict[str, str] = {
    "1001": "EA", "1002": "EA", "1012": "EA",
    "1101": "EB",
    "1121": "EC",
    "1122": "ED",
    "1123": "EE",
    "1125": "KK",
    "1131": "EF",
    "1132": "EG",
    "1221": "EH",
    "1401": "EI1", "1402": "EI1", "1404": "EI1", "1406": "EI1", "1408": "EI1", "1471": "EI1",
    "1403": "EI2",
    "1405": "EI4",
    "1411": "EI5",
    "1473": "KF", "1474": "KE", "1475": "KG",
    "1501": "EMA", "1503": "EMA", "1502": "KH",
    "1511": "EO", "1512": "KI",
    "1521": "EP",
    "1601": "EQ", "1604": "ER", "1606": "ET", "1607": "KJ", "1621": "EU",
    "1701": "EW", "1711": "EY",
    "1801": "EZ", "1811": "KA",
    "2001": "FA", "2101": "FB",
    "2201": "FC", "2202": "FD", "2203": "FE", "2205": "FX",
    "2211": "FF", "2221": "FG", "2231": "FH", "2232": "FI", "2241": "FJ",
    "2401": "FT", "2501": "FM", "2502": "FN", "2503": "FY",
    "2701": "FO", "2901": "FR",
    "4001": "GA", "4002": "GB", "4101": "GC", "4102": "GG", "4103": "GD", "4104": "GD",
}

JOURNAL_CAS_TO_SUBJECT: dict[str, str] = {
    "6001": "HA", "6051": "HA",
    "6401": "HB", "6402": "HB",
    "6403": "HC",
    "6601": "HD",
    "6602": "HE",
    "6603": "HF",
    "6701": "HG",
    "6101": "HH",
    "6111": "HI",
    "6112": "HQ",
    "6115": "HP",
    "6301": "HJ",
    "6711": "HK",
    "6801": "HL",
}

_DEBIT_JOURNAL_SUBJECTS = {"HB", "HC", "HD", "HE", "HF", "HG", "HK", "HL"}
_NAME_CLEAN_RE = re.compile(r"[\s\-—–_\(\)（）:：、，,]+")
_DATE_RE = re.compile(r"(20\d{2})\s*[-/年\.]\s*(1[0-2]|0?[1-9])\s*[-/月\.]\s*(3[01]|[12]\d|0?[1-9])(?![0-9])")


def _norm_label(text: Any) -> str:
    if text is None:
        return ""
    return _NAME_CLEAN_RE.sub("", str(text)).strip().casefold()


def _cas_prefix(code: str) -> str:
    digits = re.match(r"^(\d{4})", code.strip())
    return digits.group(1) if digits else ""


def _discover_ledger_files(inputs: Sequence[Path]) -> list[Path]:
    files: list[Path] = []
    seen: set[Path] = set()
    for raw in inputs:
        p = raw.expanduser().resolve()
        if p.is_dir():
            for child in sorted(p.rglob("*")):
                if child.is_file() and not child.name.startswith("~$") and child.suffix.lower() in (".xlsx", ".xlsm"):
                    if child not in seen:
                        seen.add(child)
                        files.append(child)
        elif p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm"):
            if p not in seen:
                seen.add(p)
                files.append(p)
        else:
            require(False, f"账簿路径不存在或不支持：{p.name}")
    require(bool(files), "未找到任何 .xlsx/.xlsm 账簿文件。")
    return files


def scan_ledgers(files: Sequence[Path]) -> dict[str, Any]:
    """Scan balance/journal Excel files once and extract rows + optional metadata."""
    from openpyxl import load_workbook

    balance_rows: list[dict[str, Any]] = []
    journal_groups: dict[tuple[Path, str], dict[str, dict[str, Any]]] = defaultdict(dict)
    balance_sources: set[tuple[Path, str]] = set()
    detected_company: str | None = None
    detected_period_end: str | None = None

    for path in files:
        wb = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            for ws in wb.worksheets:
                mode: str | None = None
                pending_bal_hdr = False
                header_row_idx = 0
                prev_row: tuple[Any, ...] = ()
                for r_idx, row in enumerate(ws.iter_rows(max_col=13, values_only=True), 1):
                    # Try opportunistic metadata extraction in first 5 rows before header
                    if mode is None and r_idx <= 5:
                        for cell in row:
                            if not isinstance(cell, str):
                                continue
                            s = cell.strip()
                            if detected_company is None:
                                mc = re.search(r"(?:被审计单位|单位名称|公司名称)[：:]\s*([^\s]{2,40})", s)
                                if mc:
                                    detected_company = mc.group(1)
                            if detected_period_end is None:
                                md = _DATE_RE.search(s)
                                if md:
                                    y, mo, d = int(md.group(1)), int(md.group(2)), int(md.group(3))
                                    try:
                                        detected_period_end = date(y, mo, d).isoformat()
                                    except ValueError:
                                        pass
                    if mode is None:
                        if subjects.is_balance_header(row):
                            pending_bal_hdr = True
                            prev_row = row
                            continue
                        if pending_bal_hdr:
                            if row[4:10] == ("借方", "贷方", "本期借方", "本期贷方", "借方", "贷方"):
                                mode = "balance"
                                header_row_idx = r_idx
                                balance_sources.add((path, ws.title))
                            pending_bal_hdr = False
                            prev_row = row
                            continue
                        if subjects.is_journal_header(row):
                            if row[9:13] == ("原币", "本币", "原币", "本币") and (
                                r_idx == 1 or prev_row[9:13] == ("借方", "借方", "贷方", "贷方")
                            ):
                                mode = "journal"
                                header_row_idx = r_idx
                            prev_row = row
                            continue
                        prev_row = row
                        continue

                    if mode == "balance" and r_idx > header_row_idx:
                        if row[0] in (None, ""):
                            continue
                        code = subjects.code_text(row[0])
                        pref = _cas_prefix(code)
                        if not pref:
                            continue
                        name = str(row[1] or "").strip()
                        if not name or name.startswith(("=", "#")):
                            continue
                        aux = str(row[2]).strip() if row[2] not in (None, "") else None
                        balance_rows.append({
                            "path": path,
                            "sheet": ws.title,
                            "row": r_idx,
                            "code": code,
                            "prefix": pref,
                            "name": name,
                            "aux": aux,
                            "subject": BALANCE_CAS_TO_SUBJECT.get(pref),
                        })
                    elif mode == "journal" and r_idx > header_row_idx:
                        if len(row) < 13 or row[5] in (None, ""):
                            continue
                        code = subjects.code_text(row[5])
                        pref = _cas_prefix(code)
                        if not pref:
                            continue
                        subj = JOURNAL_CAS_TO_SUBJECT.get(pref)
                        if not subj:
                            continue
                        desc = str(row[4] or "").strip()
                        if "结转" in desc:
                            continue
                        bucket = journal_groups[(path, ws.title)].setdefault(code, {
                            "code": code,
                            "prefix": pref,
                            "subject": subj,
                            "name": str(row[6] or "").strip() or desc,
                            "count": 0,
                        })
                        bucket["count"] += 1
        finally:
            wb.close()

    return {
        "balanceRows": balance_rows,
        "balanceSources": sorted(balance_sources),
        "journalGroups": journal_groups,
        "company": detected_company,
        "periodEnd": detected_period_end,
    }


def _load_optional_json(path: Path | None) -> dict[str, Any]:
    if path is None or not path.is_file():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _detect_xll_only_errors(template_path: Path, diag_entry: Mapping[str, Any] | None) -> list[dict[str, str]] | None:
    """Return exact acceptedExistingErrors iff diag proves every blank recalc error
    is strictly #NAME?/#N/A originating from _xll.* calls (zero #REF!, zero sum_range)."""
    if not diag_entry:
        return None
    if diag_entry.get("srs"):
        return None
    errs = diag_entry.get("errs") or []
    if not errs:
        return None
    if not any(bool(e.get("isXll")) for e in errs):
        return None
    if any(e.get("val") not in ("#NAME?", "#N/A") for e in errs):
        return None
    # Extra XML sanity check: ensure workbook actually contains _xll. formulas.
    has_xll_xml = False
    with zipfile.ZipFile(template_path, "r") as zf:
        wbp = _workbook_part(zf)
        for _sn, part in _worksheet_parts(zf, wbp):
            for _coord, ftxt in _formula_nodes(zf.read(part)):
                if ftxt and "_xll." in ftxt.lower():
                    has_xll_xml = True
                    break
            if has_xll_xml:
                break
    if not has_xll_xml:
        return None
    return [{"location": str(e["loc"]), "errorValue": str(e["val"])} for e in errs]


def _pick_version(candidates: list[dict[str, Any]], standard: str) -> dict[str, Any]:
    if len(candidates) == 1:
        return candidates[0]
    want_token = "新准则" if standard == "new" else "旧准则"
    matched = [c for c in candidates if want_token in c["name"]]
    if matched:
        return sorted(matched, key=lambda c: (c["rank"], c["name"]))[0]
    return sorted(candidates, key=lambda c: (c["rank"], c["name"]))[0]


def resolve_templates(
    *,
    template_dir: Path | None,
    repaired_dir: Path | None,
    standard: str = "new",
) -> dict[str, dict[str, Any]]:
    """Index best available template copy per subject code.

    Rank preference:
      0 = repaired blank-clean copy
      1 = untouched original full-passed copy
      2 = repaired pure-_xll.* copy (requires --signoff-xll at fill time)
      3 = honestly blocked copy (never auto-filled)
    """
    acc = subjects._read_acceptance()[0]
    verify_rep = _load_optional_json(repaired_dir / "_verify_report.json") if repaired_dir else {}
    repair_rep = _load_optional_json(repaired_dir / "_repair_report.json") if repaired_dir else {}
    live_diag = _load_optional_json(repaired_dir / "_blk27_live_diag.json") if repaired_dir else {}

    clean_rep_ids = {x["originalTemplateId"] for x in verify_rep.get("fullyClean", [])}
    blocked_rep_map = {x["originalTemplateId"]: x for x in verify_rep.get("stillBlocked", [])}
    rep_rel_by_id = {rec["originalTemplateId"]: rec["relativePath"] for rec in repair_rep.get("records", [])}

    by_code: dict[str, list[dict[str, Any]]] = defaultdict(list)
    seen_orig_ids: set[str] = set()

    # 1) Repaired copies first (preferred when clean or pure-_xll.*)
    if repaired_dir and repaired_dir.is_dir():
        for rec in repair_rep.get("records", []):
            tid = rec["originalTemplateId"]
            path = repaired_dir / rec["relativePath"]
            if not path.is_file():
                continue
            try:
                resolved_tid, layout = subjects.identify(path)
            except _FillError:
                continue
            if resolved_tid != tid:
                continue
            seen_orig_ids.add(tid)
            if tid in clean_rep_ids:
                rank, status, xll_errs = 0, "repaired_clean", None
            else:
                xll_errs = _detect_xll_only_errors(path, live_diag.get(rec["name"]))
                if xll_errs is not None:
                    rank, status = 2, "repaired_xll"
                else:
                    fts = (blocked_rep_map.get(tid) or {}).get("failureTypes") or ["blocked"]
                    rank, status = 3, "blocked:" + ",".join(fts)
            by_code[layout["code"]].append({
                "code": layout["code"],
                "name": layout["name"],
                "templateId": tid,
                "path": path,
                "layout": layout,
                "sourceKind": "repaired",
                "status": status,
                "rank": rank,
                "xllErrors": xll_errs,
            })

    # 2) Untouched originals
    if template_dir and template_dir.is_dir():
        catalog = subjects.catalog()
        for path in sorted(template_dir.rglob("*.xlsx")):
            if path.name.startswith("~$"):
                continue
            sha = hashlib.sha256(path.read_bytes()).hexdigest()
            if sha not in catalog:
                continue
            tid = sha[:12]
            if tid in seen_orig_ids:
                continue
            layout = catalog[sha]
            acc_status = (acc.get(sha) or {}).get("status", "registered")
            if acc_status == "full-passed":
                rank, status = 1, "original_clean"
            else:
                rank, status = 3, f"blocked:{acc_status}"
            by_code[layout["code"]].append({
                "code": layout["code"],
                "name": layout["name"],
                "templateId": tid,
                "path": path,
                "layout": layout,
                "sourceKind": "original",
                "status": status,
                "rank": rank,
                "xllErrors": None,
            })

    return {code: _pick_version(cands, standard) for code, cands in by_code.items()}


def _find_label_col(table: Mapping[str, Any], allowed_cols: set[str]) -> str | None:
    cols_meta = table.get("columns") or {}
    for col, title in cols_meta.items():
        if col in allowed_cols and any(kw in str(title) for kw in ("项目", "科目", "名称", "开户行", "客户", "供应商")):
            return col
    return None


def _build_balance_profile(
    tpl: Mapping[str, Any],
    rows: list[dict[str, Any]],
    *,
    company: str | None,
    period_end: str | None,
    allow_xll: bool,
) -> tuple[dict[str, Any] | None, dict[str, Any] | None, str | None]:
    layout = tpl["layout"]
    # Pick primary balance table with the largest total roll capacity.
    best_tab = None
    best_blocks: list[tuple[int, int, str, str]] = []
    for tname, tbl in layout["tables"].items():
        blocks = [tuple(b) for b in tbl.get("ranges", []) if b[3] and len(b[3]) == 5]
        cap = sum(b[1] - b[0] + 1 for b in blocks)
        best_cap = sum(b[1] - b[0] + 1 for b in best_blocks)
        if cap > best_cap:
            best_tab, best_blocks = tname, blocks
    if not best_tab or not best_blocks:
        return None, None, "模板未登记可用余额表滚存区"

    tbl = layout["tables"][best_tab]
    labels_norm = {_norm_label(v): int(k) for k, v in (tbl.get("labels") or {}).items()}
    # Build ordered writable slot pool across all roll blocks in best_tab.
    slots: list[tuple[int, set[str], str]] = []
    labeled_rows: set[int] = set(labels_norm.values())
    for r1, r2, cols_csv, roll in best_blocks:
        allowed = set(cols_csv.split(","))
        for r in range(r1, r2 + 1):
            slots.append((r, allowed, roll))
    slot_by_row = {r: (allowed, roll) for r, allowed, roll in slots}

    # Verify all rows come from the same (path, sheet) for single-profile subject filling.
    src_pairs = {(r["path"], r["sheet"]) for r in rows}
    if len(src_pairs) != 1:
        return None, None, "同一科目分散在多个余额表文件/工作表，请先合并或拆分"
    src_path, src_sheet = next(iter(src_pairs))

    # Stage 1: match exact/normalized template labels; Stage 2: allocate open slots.
    used_rows: set[int] = set()
    entries: list[dict[str, Any]] = []
    unmatched: list[dict[str, Any]] = []
    label_writes: list[tuple[int, str, int, str]] = []  # (target_row, col, src_row, src_name)

    for rec in rows:
        hit_r = labels_norm.get(_norm_label(rec["name"]))
        if hit_r is not None and hit_r in slot_by_row and hit_r not in used_rows:
            used_rows.add(hit_r)
            bal_spec: dict[str, str] = {"code": rec["code"], "name": rec["name"]}
            if rec["aux"]:
                bal_spec["aux"] = rec["aux"]
            entries.append({"sheet": best_tab, "row": hit_r, "balance": bal_spec})
        else:
            unmatched.append(rec)

    free_slots = [(r, allowed, roll) for r, allowed, roll in slots if r not in used_rows and r not in labeled_rows]
    if len(unmatched) > len(free_slots):
        return None, None, f"待填明细 {len(unmatched)} 行超过模板可写空行 {len(free_slots)} 行（拒绝截断）"

    for rec, (target_r, allowed, _roll) in zip(unmatched, free_slots):
        used_rows.add(target_r)
        bal_spec = {"code": rec["code"], "name": rec["name"]}
        if rec["aux"]:
            bal_spec["aux"] = rec["aux"]
        entry: dict[str, Any] = {"sheet": best_tab, "row": target_r, "balance": bal_spec}
        lbl_col = _find_label_col(tbl, allowed)
        if lbl_col is not None:
            entry["fields"] = {lbl_col: f"{src_sheet}!B{rec['row']}"}
            label_writes.append((target_r, lbl_col, rec["row"], rec["name"]))
        entries.append(entry)

    toc: dict[str, str] = {}
    if company and "company" in layout.get("toc", {}):
        toc["company"] = company
    if period_end and "periodEnd" in layout.get("toc", {}):
        toc["periodEnd"] = period_end
    verify_cfg: dict[str, Any] = {"allowExistingPlaceholders": True}
    if allow_xll and tpl["xllErrors"]:
        verify_cfg["acceptedExistingErrors"] = tpl["xllErrors"]

    profile = {
        "version": 1,
        "kind": "subject",
        "templateId": tpl["templateId"],
        "subject": tpl["code"],
        "source": {"sheet": src_sheet},
        "entries": entries,
        "toc": toc,
        "verify": verify_cfg,
    }
    meta = {
        "mode": "balance",
        "dataPath": src_path,
        "targetSheet": best_tab,
        "mappedRows": len(entries),
        "autoLabelMapped": len(entries) - len(unmatched),
        "autoSlotAllocated": len(unmatched),
    }
    return profile, meta, None


def _build_journal_profile(
    tpl: Mapping[str, Any],
    src_path: Path,
    src_sheet: str,
    code_groups: list[dict[str, Any]],
    *,
    company: str | None,
    period_end: str | None,
    allow_xll: bool,
) -> tuple[dict[str, Any] | None, dict[str, Any] | None, str | None]:
    layout = tpl["layout"]
    if "periodEnd" not in layout.get("toc", {}):
        return None, None, "模板目录未登记 periodEnd，不能自动核对序时账期间"
    if not period_end:
        return None, None, "序时账缺少截止日，请传 --period-end YYYY-MM-DD"

    j_tab = next(((tn, t) for tn, t in layout["tables"].items() if t.get("journal") and t["journal"].get("rows")), None)
    if j_tab is None:
        return None, None, "模板未登记可写序时账损益行"
    tname, tbl = j_tab
    j_rows: list[int] = list(tbl["journal"]["rows"])
    labels_norm = {_norm_label(v): int(k) for k, v in (tbl.get("labels") or {}).items()}
    direction = "借" if tpl["code"] in _DEBIT_JOURNAL_SUBJECTS else "贷"

    used_rows: set[int] = set()
    entries: list[dict[str, Any]] = []
    unmatched: list[dict[str, Any]] = []
    for grp in sorted(code_groups, key=lambda g: g["code"]):
        tail = grp["name"].split("\\")[-1].split("/")[-1]
        hit_r = labels_norm.get(_norm_label(grp["name"])) or labels_norm.get(_norm_label(tail))
        if hit_r is not None and hit_r in j_rows and hit_r not in used_rows:
            used_rows.add(hit_r)
            entries.append({"sheet": tname, "row": hit_r, "journal": {"codes": [grp["code"]], "direction": direction}})
        else:
            unmatched.append(grp)

    free_rows = [r for r in j_rows if r not in used_rows and r not in labels_norm.values()]
    if len(unmatched) > len(free_rows):
        return None, None, f"序时账科目 {len(unmatched)} 个超过模板可写损益行 {len(free_rows)} 行（拒绝截断）"
    for grp, r in zip(unmatched, free_rows):
        used_rows.add(r)
        entries.append({"sheet": tname, "row": r, "journal": {"codes": [grp["code"]], "direction": direction}})

    toc: dict[str, str] = {"periodEnd": period_end}
    if company and "company" in layout.get("toc", {}):
        toc["company"] = company
    verify_cfg: dict[str, Any] = {"allowExistingPlaceholders": True}
    if allow_xll and tpl["xllErrors"]:
        verify_cfg["acceptedExistingErrors"] = tpl["xllErrors"]

    profile = {
        "version": 1,
        "kind": "subject",
        "templateId": tpl["templateId"],
        "subject": tpl["code"],
        "source": {"sheet": src_sheet},
        "entries": entries,
        "toc": toc,
        "verify": verify_cfg,
    }
    meta = {
        "mode": "journal",
        "dataPath": src_path,
        "targetSheet": tname,
        "mappedRows": len(entries),
        "direction": direction,
        "autoLabelMapped": len(entries) - len(unmatched),
        "autoSlotAllocated": len(unmatched),
    }
    return profile, meta, None


def run_auto(
    *,
    data_inputs: Sequence[Path],
    out_dir: Path,
    template_dir: Path | None = None,
    repaired_dir: Path | None = None,
    codes: Sequence[str] | None = None,
    standard: str = "new",
    company: str | None = None,
    period_end: str | None = None,
    signoff_xll: bool = False,
    dry_run: bool = False,
    overwrite: bool = False,
    excel_daemon: bool = True,
    verifier: str | Path | None = None,
) -> dict[str, Any]:
    """Discover ledgers, auto-select templates & mappings, run fill-batch, and summarize."""
    files = _discover_ledger_files(data_inputs)
    if template_dir is None:
        env_tpl = os.environ.get("WORKPAPER_TEMPLATE_DIR")
        template_dir = Path(env_tpl) if env_tpl else None
    if repaired_dir is None:
        env_rep = os.environ.get("WORKPAPER_REPAIRED_DIR")
        repaired_dir = Path(env_rep) if env_rep else None
    require(bool(template_dir or repaired_dir), "请提供 --template-dir / --repaired-dir 或设置对应环境变量。")
    require(standard in ("new", "old"), "--standard 仅支持 new 或 old。")

    scan = scan_ledgers(files)
    eff_company = company or scan["company"]
    eff_period_end = period_end or scan["periodEnd"]
    if eff_period_end:
        subjects._parse_period_end(eff_period_end)

    resolved = resolve_templates(template_dir=template_dir, repaired_dir=repaired_dir, standard=standard)
    wanted = {c.strip().upper() for c in codes if c.strip()} if codes else None

    bal_by_subj: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in scan["balanceRows"]:
        if row["subject"]:
            bal_by_subj[row["subject"]].append(row)

    jrn_by_subj: dict[str, list[tuple[Path, str, dict[str, Any]]]] = defaultdict(list)
    for (p, sh), grp_map in scan["journalGroups"].items():
        for grp in grp_map.values():
            jrn_by_subj[grp["subject"]].append((p, sh, grp))

    candidate_codes = sorted(wanted if wanted is not None else (set(bal_by_subj) | set(jrn_by_subj)))
    out_root = out_dir.expanduser().resolve()
    if not dry_run:
        out_root.mkdir(parents=True, exist_ok=True)

    skipped_items: list[dict[str, Any]] = []
    batch_jobs: list[dict[str, Any]] = []
    job_meta: list[dict[str, Any]] = []

    with tempfile.TemporaryDirectory(prefix="wqf_auto_") as tmp_s:
        tmp = Path(tmp_s)
        for code in candidate_codes:
            tpl = resolved.get(code)
            if tpl is None:
                skipped_items.append({"code": code, "status": "red", "reason": "未找到匹配的 2024 模板"})
                continue
            if tpl["rank"] == 3:
                skipped_items.append({"code": code, "name": tpl["name"], "status": "red", "reason": f"模板当前不可自动交付（{tpl['status']}）"})
                continue
            if tpl["status"] == "repaired_xll" and not signoff_xll:
                skipped_items.append({
                    "code": code, "name": tpl["name"], "status": "red",
                    "reason": f"纯 _xll.* 外部函数模板（{len(tpl['xllErrors'] or [])} 格），需加 --signoff-xll 显式启用受控签收",
                })
                continue

            if code in bal_by_subj:
                profile, meta, err = _build_balance_profile(
                    tpl, bal_by_subj[code], company=eff_company, period_end=eff_period_end, allow_xll=signoff_xll
                )
            elif code in jrn_by_subj:
                pairs = {(p, sh) for p, sh, _ in jrn_by_subj[code]}
                if len(pairs) != 1:
                    profile, meta, err = None, None, "同一科目分散在多个序时账文件/工作表，请先合并"
                else:
                    src_p, src_sh = next(iter(pairs))
                    profile, meta, err = _build_journal_profile(
                        tpl, src_p, src_sh, [g for _, _, g in jrn_by_subj[code]],
                        company=eff_company, period_end=eff_period_end, allow_xll=signoff_xll,
                    )
            else:
                skipped_items.append({"code": code, "name": tpl["name"], "status": "red", "reason": "账簿中未识别到该科目编码"})
                continue

            if err or profile is None or meta is None:
                skipped_items.append({"code": code, "name": tpl["name"], "status": "red", "reason": err or "无法生成自动映射"})
                continue

            pf_path = tmp / f"auto_{code}_{tpl['templateId']}.json"
            pf_path.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")
            out_path = out_root / tpl["name"]
            batch_jobs.append({
                "kind": "subject",
                "template": str(tpl["path"]),
                "data": str(meta["dataPath"]),
                "profile": str(pf_path),
                "out": str(out_path),
            })
            job_meta.append({
                "code": code,
                "name": tpl["name"],
                "templateId": tpl["templateId"],
                "sourceKind": tpl["sourceKind"],
                "templateStatus": tpl["status"],
                "xllSignoffCount": len(tpl["xllErrors"] or []) if (signoff_xll and tpl["status"] == "repaired_xll") else 0,
                **{k: v for k, v in meta.items() if k != "dataPath"},
            })

        fill_results: list[dict[str, Any]] = []
        if batch_jobs:
            batch_payload = fill_excel_batch(
                batch_jobs,
                dry_run=dry_run,
                overwrite=overwrite,
                verifier=verifier,
                excel_daemon=excel_daemon and len(batch_jobs) >= 2,
            )
            fill_results = batch_payload.get("results") or []

    green: list[dict[str, Any]] = []
    yellow: list[dict[str, Any]] = []
    red: list[dict[str, Any]] = list(skipped_items)
    for meta, jr in zip(job_meta, fill_results):
        eff = jr.get("verificationEffective") or {}
        if dry_run:
            ok = bool(jr.get("passed"))
        else:
            ok = bool(jr.get("passed") is True and eff.get("passed") is True)
        entry = {
            **meta,
            "passed": ok,
            "plannedCells": (jr.get("plan") or {}).get("cellCount"),
            "writtenCells": (jr.get("fill") or {}).get("writtenCells"),
            "reason": None if ok else ((jr.get("failures") or [{}])[0].get("message") or "未通过审核"),
        }
        if not ok:
            entry["status"] = "red"
            red.append(entry)
        elif meta["xllSignoffCount"] > 0:
            entry["status"] = "yellow"
            yellow.append(entry)
        else:
            entry["status"] = "green"
            green.append(entry)

    all_ok = len(red) == 0 and (len(green) + len(yellow)) > 0
    summary = {
        "command": "auto",
        "passed": all_ok,
        "exitCode": 0 if all_ok else (1 if fill_results else 2),
        "dryRun": dry_run,
        "detectedCompany": eff_company,
        "detectedPeriodEnd": eff_period_end,
        "counts": {
            "green": len(green),
            "yellow": len(yellow),
            "red": len(red),
            "totalAttempted": len(batch_jobs),
        },
        "green": green,
        "yellow": yellow,
        "red": red,
    }
    if not dry_run:
        lines = [
            "# 自动填写结果汇总",
            "",
            f"- 绿灯（零错通过）：**{len(green)}**",
            f"- 黄灯（含 `_xll.*` 受控签收）：**{len(yellow)}**",
            f"- 红灯（跳过/拦截）：**{len(red)}**",
            "",
            "| 状态 | 科目 | 模板 | 模式 | 模板来源 | 说明 |",
            "|---|---|---|---|---|---|",
        ]
        for badge, items in (("✅ 绿灯", green), ("🟡 黄灯", yellow), ("🔴 红灯", red)):
            for it in items:
                note = it.get("reason") or (
                    f"含 {it.get('xllSignoffCount', 0)} 格 _xll 签收" if it.get("xllSignoffCount") else f"写入 {it.get('writtenCells')} 格"
                )
                lines.append(f"| {badge} | `{it.get('code','')}` | `{it.get('name','')}` | `{it.get('mode','-')}` | `{it.get('sourceKind','-')}` | {note} |")
        (out_root / "_auto_summary.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    return summary


def auto_from_args(args: Any) -> dict[str, Any]:
    codes: list[str] = []
    for raw in args.codes or []:
        codes.extend(part.strip() for part in str(raw).split(",") if part.strip())
    try:
        return run_auto(
            data_inputs=[Path(p) for p in args.data],
            out_dir=Path(args.out_dir),
            template_dir=Path(args.template_dir) if args.template_dir else None,
            repaired_dir=Path(args.repaired_dir) if args.repaired_dir else None,
            codes=codes or None,
            standard=args.standard,
            company=args.company,
            period_end=args.period_end,
            signoff_xll=bool(args.signoff_xll),
            dry_run=bool(args.dry_run),
            overwrite=bool(args.overwrite),
            excel_daemon=not bool(args.no_daemon),
            verifier=args.verifier,
        )
    except _FillError as exc:
        return {
            "command": "auto",
            "passed": False,
            "exitCode": 2,
            "failures": [{"type": exc.failure_type, "message": exc.message}],
        }
    except Exception as exc:
        return {
            "command": "auto",
            "passed": False,
            "exitCode": 2,
            "failures": [{"type": "auto_run_failed", "message": f"{type(exc).__name__}: {exc}"}],
        }
