"""Independent recomputation from ledger rows and external source files."""

import json
from datetime import date
from decimal import Decimal

from openpyxl import load_workbook

from .build_inputs import MATERIALS, csv_rows, digest
from .evaluator import cell, require


def recompute(case, rows):
    """All balance fixtures use debit presentation. Net journal figures are dr minus cr."""
    source = case["source"]
    kind = source["kind"]
    if kind == "fab":
        return {"<.2> AP Reconciliation!B8": sum(map(Decimal, rows))}, {}
    if kind == "fields":
        return {"JA1询问被审计单位人员!B7": rows[1][0]}, {}
    if kind == "balance":
        row, = rows
        od, oc, dr, cr, ed, ec = map(Decimal, row[2:])
        opening, closing = od - oc, ed - ec
        require(opening + dr - cr == closing, "rollforward")
        if "template" not in case:
            return dict(opening=opening, debit=dr, credit=cr, closing=closing), {}
        start, debit, credit, total = {
            "ET": ("审定表!C6", "审定表!D6", "审定表!E6", "审定表!F6"),
            "EI3": ("生产成本明细表!C7", "生产成本明细表!D7", "生产成本明细表!E7", "生产成本明细表!F7"),
        }[case["id"]]
        values, totals = {start: opening, debit: dr, credit: cr}, {total: closing}
    else:
        net = {}
        for when, _, note, code, dr, cr in rows:
            require(date.fromisoformat(when) <= date.fromisoformat(source.get("periodEnd", "2025-12-31")),
                    "period_upper_bound")
            if note != "期间损益结转":
                net[code] = net.get(code, 0) + Decimal(dr) - Decimal(cr)
        if "template" not in case:
            return net, {}
        values, totals = {"审定表!C6": net["640301"]}, {"审定表!F6": net["640301"]}
    values.update({"目录!C2": "合成测试单位", "目录!F3": "2025/12/31"})
    return values, totals


def originals(case):
    files = []
    for name, sha in case["provenance"]["files"].items():
        path = MATERIALS / name
        require(digest(path) == sha, f"source hash mismatch: {name}")
        files.append(path)
    return files


def audit_flow(files, source):
    """Check mock GL against the TB (opposite source to each plan fixture)."""
    tb = load_workbook(next(p for p in files if p.suffix == ".xlsx"), read_only=True)
    try:
        accounts = {r[0]: r for r in tb.active.values if r[2] in (1, 2) and not r[10]}
    finally:
        tb.close()
    gl = csv_rows(next(p for p in files if p.suffix == ".csv"))
    if source["kind"] == "balance":
        entries = [r for r in gl if r["科目编码"] in ("1002.01", "1002.02")]
        debit, credit = [sum(Decimal(r[k] or 0) for r in entries) for k in ("借方金额", "贷方金额")]
        start = sum(accounts[k][4] - accounts[k][5] for k in ("1002.01", "1002.02"))
        return dict(opening=start, debit=debit, credit=credit, closing=start + debit - credit)
    require(sum(r["科目编码"] in source["codes"] for r in gl) == 24, "GL count")
    return {k: Decimal(str(accounts[k][6])) - Decimal(str(accounts[k][7]))
            for k in source["codes"]}


def zera(files, code):
    opening, journal, closing = [
        [r for r in csv_rows(p) if r["account_number"] == code] for p in files]
    first, = opening
    last, = closing
    start = Decimal(first["debit"] or 0) - Decimal(first["credit"] or 0)
    end = Decimal(last["debit"] or 0) - Decimal(last["credit"] or 0)
    dr, cr = [sum(Decimal(r[k] or 0) for r in journal) for k in ("debit", "credit")]
    return dict(opening=start, debit=dr, credit=cr, closing=end), start + dr - cr - end


def fab(files, expected):
    rubric, blank, aging = files
    spec = json.loads(rubric.read_text("utf8"), parse_float=Decimal)
    (sheet, rule), = [(tab["sheet"], check) for tab in spec["tabs"]
                      for check in tab["checks"] if check["kind"] == "row_value"]
    require(spec["comparison"]["numeric_absolute_tolerance"] == expected["tolerance"], "FAB tolerance")
    book = load_workbook(blank, read_only=True)
    details = load_workbook(aging, read_only=True)
    try:
        labels = [row[0] for row in book[sheet].values]
        match = rule["match"]
        start, stop = (labels.index(match[k]["A"]) for k in ("after", "before"))
        index, = (i for i in range(start + 1, stop) if labels[i] == match["key"]["A"])
        key = f"{sheet}!{rule['column_letter']}{index + 1}"
        require(cell(book, key).value is None, "FAB prefilled")
        require({key: rule["expected"]} == expected["values"], "FAB rubric drift")
        rows = details["AP Aging Detail"].iter_rows(min_row=6, max_row=80, values_only=True)
        balances = [Decimal(str(row[6])) for row in rows]
        require(len(balances) == 75, "FAB detail count")
        return {key: sum(balances)}
    finally:
        book.close()
        details.close()
