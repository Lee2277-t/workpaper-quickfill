"""Synthetic journal and standard layouts for the five additional profit/loss subjects."""

import json
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from _expense_fixture import _make_journal
from test_expense_fill import EXCEL_REASON, NODE_REASON, _excel_end_to_end_ready, _node_ready
from workpaper_quickfill.cli import build_parser, dispatch
from workpaper_quickfill.expense_fill import fill_expense

# code, name, source item, current cell, prior cell, total row
CASES = {
    "HC": ("6403", "税金及附加", "地方教育附加", "C14", "H14", 16),
    "HF": ("6603", "财务费用", "利息支出", "C6", "H6", 12),
    "HI": ("6111", "投资收益", "权益法", "D6", "J6", 13),
    "HJ": ("6301", "营业外收入", "接受捐赠", "D7", "I7", 14),
    "HK": ("6711", "营业外支出", "对外捐赠", "D6", "I6", 13),
}


def make_fixture(root, kind):
    code, name, item, cur, prev, total = CASES[kind]
    book = Workbook()
    book.active.title = "目录"
    book.active["C3"] = name
    audit = book.create_sheet("投资收益审定表" if kind == "HI" else "审定表")
    audit["B1"] = name + "审定表"
    audit["B4" if kind != "HI" else "B5"] = "项目名称"
    audit[cur[0] + ("4" if kind == "HC" else "5")] = "本期未审数"
    audit[prev[0] + ("4" if kind == "HC" else "5")] = "上期审定数"
    audit[f"B{total}"] = "合计"
    adjusted = "F" if cur[0] == "C" else "G"
    for row in range(6, total):
        audit[f"{adjusted}{row}"] = f"=ROUND(SUM({cur[0]}{row}:{chr(ord(adjusted)-1)}{row}),2)"
    for col in (cur[0], adjusted, prev[0]):
        audit[f"{col}{total}"] = f"=ROUND(SUM({col}6:{col}{total-1}),2)"
    if kind == "HF":
        for row, label in enumerate(("利息支出", "减：利息收入", "汇兑损失", "减：汇兑收益", "银行手续费", "其他"), 6):
            audit[f"B{row}"] = label
        for c in ("C", "F", "H"):
            audit[f"{c}12"] = f"=ROUND({c}6-{c}7+{c}8-{c}9+SUM({c}10:{c}11),2)"
        m = book.create_sheet("财务费用月明细表")
        for col, label in zip("ACDFGIJ", ("月份", "利息支出", "利息收入", "汇兑损失", "汇兑收益", "银行手续费", "其他")):
            m[col + "4"] = label
        for row in range(6, 20):
            m[f"A{row}"] = f"{row-5}月" if row < 18 else ("合计" if row == 18 else "上期数")
            m[f"E{row}"] = f"=ROUND(C{row}-D{row},2)"
            m[f"H{row}"] = f"=ROUND(F{row}-G{row},2)"
            m[f"B{row}"] = f"=ROUND(E{row}+H{row}+I{row}+J{row},2)"
        for col in "CDFGIJ":
            m[col + "18"] = f"=ROUND(SUM({col}6:{col}17),2)"
    elif kind in ("HJ", "HK"):
        audit["B" + cur[1:]] = item
        m = book.create_sheet("明细表" if kind == "HJ" else "月度明细表")
        bottom = 19 if kind == "HJ" else 16
        m["A5"] = "项目名称"
        for month in range(1, 13):
            m.cell(5, month + 1, f"{month}月")
        m[f"A{bottom}"] = "合计"
        m[f"A{bottom+2}"] = "上年同期未审数及审定数"
        for col in "BCDEFGHIJKLM":
            m[f"{col}{bottom}"] = f"=ROUND(SUM({col}6:{col}{bottom-1}),2)"
        for row in range(6, bottom+3):
            m[f"N{row}"] = f"=ROUND(SUM(B{row}:M{row}),2)"
    elif kind == "HC":
        audit["B7"], audit["B14"], audit["B15"] = "城市维护建设税", "……", "……"
    else:
        audit["B6"], audit["B7"], audit["B12"] = "权益法核算的长期股权投资收益", "成本法核算的长期股权投资收益", "其他投资收益"
    book.save(root / "template.xlsx")

    def record(month, label, amount, summary="发生"):
        is_debit = (amount > 0) != (kind in ("HI", "HJ"))
        dr, cr = (abs(amount), None) if is_debit else (None, abs(amount))
        return [month, 10, "记-1", 1, summary, code + "01", name + "\\" + label, "", "人民币", dr, dr, cr, cr]

    rows = [record(1, item, 100.25), record(2, item, -5), record(12, item, -95.25, "结转损益")]
    prior = [record(3, item, 40)]
    if kind == "HF":
        rows.extend([record(3, "利息收入", -20.10), record(4, "汇兑收益", -10)])
        prior.append(record(3, "利息收入", -7))
    _make_journal(root / "current.xlsx", rows)
    _make_journal(root / "prior.xlsx", prior)
    cfg = {"kind": "expense", "subject": code, "source": {"prior": "prior.xlsx"},
           "toc": {"company": "甲公司", "periodEnd": "2026/12/31"}}
    (root / "profile.json").write_text(json.dumps(cfg), "utf-8")
    return dict(template=root / "template.xlsx", data=root / "current.xlsx",
                profile=root / "profile.json", out=root / "out.xlsx")


class ProfitFillTests(unittest.TestCase):
    @unittest.skipUnless(_node_ready(), NODE_REASON)
    def test_cli_previews_each_standard_layout(self):
        for kind, (code, name, *_) in CASES.items():
            with self.subTest(kind=kind), tempfile.TemporaryDirectory() as tmp:
                args = make_fixture(Path(tmp), kind)
                argv = ["fill", "--dry-run"]
                for k, v in args.items():
                    argv.extend(["--" + k, str(v)])
                r, rc = dispatch(build_parser().parse_args(argv))
                self.assertEqual(rc, 0, r["failures"])
                self.assertEqual(r["plan"]["subjectCode"], code)
                self.assertEqual(r["plan"]["subjectName"], name)
                self.assertEqual(r["plan"]["current"]["closingSkipped"], 1)
                self.assertEqual([v["ok"] for v in r["plan"]["checks"]], [True, True])
                self.assertFalse(args["out"].exists())

    @unittest.skipUnless(_excel_end_to_end_ready(), EXCEL_REASON)
    def test_recalculated_current_prior_and_monthly_values(self):
        for kind, (_, _, label, cur, prev, total) in CASES.items():
            with self.subTest(kind=kind), tempfile.TemporaryDirectory() as tmp:
                args = make_fixture(Path(tmp), kind)
                before = args["template"].read_bytes()
                result = fill_expense(**args)
                self.assertTrue(result["passed"], result["failures"])
                self.assertEqual(before, args["template"].read_bytes())
                self.assertGreaterEqual(result["fill"]["verifiedTotals"], 2)
                self.assertEqual(result["fill"]["verifiedCells"], result["fill"]["plannedCells"])
                book = load_workbook(args["out"], data_only=True)
                audit = book.worksheets[1]
                self.assertEqual([audit[cur].value, audit[prev].value], [95.25, 40])
                totals = [audit[f"{c[0]}{total}"].value for c in [cur, prev]]
                self.assertEqual(totals, [65.15, 33] if kind == "HF" else [95.25, 40])
                if kind == "HC":
                    self.assertEqual(audit["B14"].value, label)
                if kind == "HF":
                    m = book.worksheets[2]
                    self.assertEqual([audit["C7"].value, audit["C9"].value, audit["H7"].value], [20.1, 10, 7])
                    self.assertEqual([m[c].value for c in ("D8", "G9", "D19", "B18", "B19")], [20.1, 10, 7, 65.15, 33])
                if kind in ("HJ", "HK"):
                    m = book.worksheets[2]
                    self.assertEqual([m[c].value for c in ("A6", "B6", "C6")], [label, 100.25, -5])
                    self.assertEqual(m["D21" if kind == "HJ" else "D18"].value, 40)

    @unittest.skipUnless(_node_ready(), NODE_REASON)
    def test_unsafe_layouts_and_unconfirmed_journals_stop_at_preview(self):
        for kind, source, sheet, addr, value in [
            ("HC", "template", "审定表", "D7", 100),
            ("HF", "template", "审定表", "C12", "=SUM(C6:C11)"),
            ("HF", "template", "财务费用月明细表", "A6", "2月"),
            ("HI", "data", "新的工作表", "G2", "投资收益\\其他债券处置"),
            ("HJ", "template", "审定表", "G7", None),
            ("HJ", "data", "新的工作表", "G2", "营业外收入\\政府补助"),
            ("HK", "data", "新的工作表", "E2", "罚款"),
            ("HK", "data", "新的工作表", "A2", "13"),
            ("HC", "data", "新的工作表", "K2", "1,23"),
            ("HC", "data", "新的工作表", "K2", "=10+2"),
            ("HC", "data", "新的工作表", "K2", "#REF!"),
            ("HC", "data", "新的工作表", "K2", 0.001),
            ("HC", "data", "新的工作表", "E2", "项目结转待确认"),
        ]:
            with self.subTest(kind=kind, addr=addr), tempfile.TemporaryDirectory() as tmp:
                args = make_fixture(Path(tmp), kind)
                book = load_workbook(args[source])
                book[sheet][addr] = value
                book.save(args[source])
                r = fill_expense(**args, dry_run=True, allow_expense_warnings=True)
                self.assertEqual(r["exitCode"], 2, r["failures"])
                self.assertFalse(args["out"].exists())
                self.assertNotIn("其他债券处置", json.dumps(r, ensure_ascii=False))

    def test_same_journal_for_both_periods_is_rejected(self):
        with tempfile.TemporaryDirectory() as tmp:
            args = make_fixture(Path(tmp), "HC")
            r = fill_expense(**args, prior_data=args["data"], dry_run=True)
            self.assertEqual(r["failures"][0]["type"], "excel_expense_same_period_data")
            self.assertFalse(args["out"].exists())

    @unittest.skipUnless(_excel_end_to_end_ready(), EXCEL_REASON)
    def test_override_and_cross_month_reversal(self):
        with tempfile.TemporaryDirectory() as tmp:
            args = make_fixture(Path(tmp), "HJ")
            book = load_workbook(args["data"])
            book.active["G2"] = "营业外收入\\捐赠款"
            book.active["J3"] = book.active["K3"] = 100.25
            book.save(args["data"])
            cfg = json.loads(args["profile"].read_text("utf-8"))
            cfg["overrides"] = {"6301|捐赠款|": "接受捐赠"}
            args["profile"].write_text(json.dumps(cfg), "utf-8")
            r = fill_expense(**args)
            self.assertTrue(r["passed"], r["failures"])
            self.assertEqual(r["plan"]["cellCount"], 7)
            book = load_workbook(args["out"], data_only=True)
            self.assertEqual(book["审定表"]["D14"].value, 0)
            self.assertEqual([book["明细表"][c].value for c in ("A6", "B6", "C6", "N19")],
                             ["接受捐赠", 100.25, -100.25, 0])

    @unittest.skipUnless(_excel_end_to_end_ready(), EXCEL_REASON)
    def test_wrong_recalculated_total_never_replaces_old_delivery(self):
        with tempfile.TemporaryDirectory() as tmp:
            args = make_fixture(Path(tmp), "HC")
            book = load_workbook(args["template"])
            book["审定表"]["C16"] = "=ROUND(SUM(C6:C15)+0.01,2)"
            book.save(args["template"])
            args["out"].write_bytes(b"approved")
            r = fill_expense(**args, overwrite=True)
            self.assertEqual(r["exitCode"], 1)
            self.assertEqual(r["failures"][0]["type"], "excel_expense_total_mismatch")
            self.assertEqual(args["out"].read_bytes(), b"approved")
