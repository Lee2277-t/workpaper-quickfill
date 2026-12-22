"""Extract small public ledger fixtures. Never derive scoring keys here."""

import csv
import hashlib
import json
import os
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook

HERE = Path(__file__).resolve().parent
MATERIALS = Path(os.environ.get("WQF_MATERIALS_ROOT", str(HERE.parent.parent / "audit-practice-materials")))


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def csv_rows(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))


def extract(name, files):
    if name == "fab-aging":
        wb = load_workbook(files[2], read_only=True)
        try:
            return [str(r[6]) for r in wb["AP Aging Detail"].iter_rows(
                min_row=6, max_row=80, values_only=True)]
        finally:
            wb.close()
    if name == "af-tb":
        wb = load_workbook(files[0], read_only=True, data_only=True)
        try:
            row, = (r for r in wb.active.values if r[0] == "1002")
            return [[*row[:2], *map(str, row[4:10])]]
        finally:
            wb.close()
    if name == "af-gl":
        return [[r["记账日期"], r["凭证号"], r["摘要"], r["科目编码"],
                 r["借方金额"] or "0", r["贷方金额"] or "0"]
                for r in csv_rows(files[0]) if r["科目编码"] in {"6001.01", "6001.02"}]

    code = {"zera-ar": "1100", "zera-missing": "1200"}[name]
    opening, journal, closing = [
        [r for r in csv_rows(path) if r["account_number"] == code] for path in files
    ]
    start, = opening
    if len(closing) != 1:
        raise ValueError("expected unique closing balance")
    amounts = []
    for rows in (opening, journal, closing):
        for side in ("debit", "credit"):
            amounts.append(str(sum(Decimal(r[side] or 0) for r in rows)))
    return [[code, start["account_name"], *amounts]]


def workbook(kind, rows):
    book = Workbook()
    ws = book.active
    ws.title = "来源"
    if kind == "balance":
        ws.append(["科目编码", "科目名称", "", "币种", "期初余额", "期初余额",
                   "本期借方", "本期贷方", "期末余额", "期末余额"])
        ws.append(["科目编码", "科目名称", "辅助核算", "币种", "借方", "贷方",
                   "本期借方", "本期贷方", "借方", "贷方"])
        for code, name, *amounts in rows:
            ws.append([code, name, None, "本币", *map(Decimal, amounts)])
    elif kind == "journal":
        ws.append(["月", "日", "凭证号", "分录号", "摘要", "科目编码", "科目名称",
                   "辅助项", "币种", "原币", "本币", "原币", "本币"])
        for n, (when, voucher, note, code, dr, cr) in enumerate(rows, 1):
            day = date.fromisoformat(when)
            ws.append([day.month, day.day, voucher, n, note, code, "", "", "本币",
                       Decimal(dr), Decimal(dr), Decimal(cr), Decimal(cr)])
    else:
        for row in rows:
            ws.append(row)
    return book


if __name__ == "__main__":
    for path in sorted(HERE.glob("cases/*/case.json")):
        case = json.loads(path.read_text("utf8"))
        if "files" not in case["provenance"] or case["id"] in ("N1", "N2"):
            continue
        name = case["source"]["input"]
        files = []
        for file, sha in case["provenance"]["files"].items():
            source = MATERIALS / file
            if digest(source) != sha:
                raise ValueError(f"upstream changed: {file}")
            files.append(source)
        data = extract(name, files)
        content = json.dumps(data, ensure_ascii=False, separators=(",", ":")) + "\n"
        if hashlib.sha256(content.encode()).hexdigest() != case["source"]["sha256"]:
            raise ValueError(f"fixture changed: {name}")
        (HERE / "inputs" / f"{name}.json").write_bytes(content.encode())
        print(name)
