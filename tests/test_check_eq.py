import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

from openpyxl import Workbook
from workpaper_quickfill.cli import main


def _build_cards(path: Path, rows=None, total=(150, 30, 120)):
    wb = Workbook()
    ws = wb.active
    ws.title = "卡片"
    ws["A1"] = "资产卡片列表"
    headers = {"A2": "卡片编号", "B2": "资产编号", "C2": "资产名称", "D2": "资产类别", "E2": "资产原值", "F2": "累计折旧", "I2": "净值", "U2": "使用状况"}
    for ref, val in headers.items():
        ws[ref] = val
    rows = rows if rows is not None else [
        ("K001", "001", "合成设备A", "设备", 100, 20, 80, "在用"),
        ("K003", "003", "合成设备C", "设备", 50, 10, 40, "在用"),
        ("K000", "000", "合成设备Z", "设备", 0, 0, 0, None),
    ]
    for idx, (cid, aid, name, cat, cost, dep, net, status) in enumerate(rows, start=3):
        ws[f"A{idx}"], ws[f"B{idx}"], ws[f"C{idx}"], ws[f"D{idx}"] = cid, aid, name, cat
        ws[f"E{idx}"], ws[f"F{idx}"], ws[f"I{idx}"], ws[f"U{idx}"] = cost, dep, net, status
    tail = len(rows) + 3
    ws[f"A{tail}"] = "合计"
    ws[f"E{tail}"], ws[f"F{tail}"], ws[f"I{tail}"] = total
    wb.save(path)


def _build_workpaper(path: Path, detail_rows=None, detail_total=None, period="2025/12/31", audit_override=None):
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "固定资产、累计折旧、减值准备明细表"
    ws1["A2"], ws1["C3"] = "被审计单位：主体甲", period
    ws1["B4"], ws1["C4"], ws1["D4"] = "资产名称", "资产类别", "资产编号"
    l_w = ["期初原值", "本期增加", "本期减少", "期末原值", "期初累计折旧", "本期增加", "本期减少", "期末累计折旧", "期初减值准备", "本期增加", "本期减少", "期末减值准备"]
    for i, title in enumerate(l_w + ["本期增加", "本期减少"] * 3, start=12):
        ws1.cell(5, i, title)
    for i, title in enumerate(["原值", "累计折旧", "减值准备", "净值"], start=30):
        ws1.cell(5, i, title)
    detail_rows = detail_rows if detail_rows is not None else [
        ("合成设备A", "设备", "001", [100, 0, 0, 100, 10, 10, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 100, 20, 0, 80]),
        ("合成设备B", "设备", "002", [100, 0, 100, 0, 20, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
        ("合成设备C", "设备", "003", [100, 0, 50, 50, 20, 0, 10, 10, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 50, 10, 0, 40]),
    ]
    for r_idx, (name, cat, aid, nums) in enumerate(detail_rows, start=6):
        ws1[f"B{r_idx}"], ws1[f"C{r_idx}"], ws1[f"D{r_idx}"] = name, cat, aid
        for c_offset, val in enumerate(nums):
            ws1.cell(r_idx, 12 + c_offset, val)
    tail = len(detail_rows) + 6
    ws1[f"A{tail}"] = "合计"
    totals = detail_total if detail_total is not None else [sum(r[3][i] for r in detail_rows) for i in range(22)]
    for c_offset, val in enumerate(totals):
        ws1.cell(tail, 12 + c_offset, val)

    ws2 = wb.create_sheet("固定资产审定表")
    ws2["B2"], ws2["B3"] = "被审计单位：主体甲", f"财务报表截止日/期间：{period}"
    ws2["B6"], ws2["B14"], ws2["B22"], ws2["B30"] = "一、原价", "二、累计折旧", "三、减值准备", "四、账面价值"
    audit = {6: (300, 0, 150, 150, 150), 14: (50, 30, 10, 30, 30), 22: (0, 0, 0, 0, 0), 30: (250, None, None, 120, 120)}
    if audit_override:
        audit.update(audit_override)
    for row, (c, d, e, f, m) in audit.items():
        ws2[f"C{row}"], ws2[f"F{row}"], ws2[f"M{row}"] = c, f, m
        if d is not None:
            ws2[f"D{row}"], ws2[f"E{row}"] = d, e
    wb.save(path)


def _build_statement(path: Path, year="2025年", month="12月", beg=250, end=120):
    wb = Workbook()
    ws = wb.active
    ws.title = "资产负债表"
    ws["B2"], ws["E3"], ws["F3"], ws["I3"] = "编制单位:主体甲", year, month, "单位：元"
    ws["D4"], ws["E4"] = "年初数", "期末数"
    ws["B27"], ws["D27"], ws["E27"] = "固定资产净值", beg, end
    wb.save(path)


class TestCheckEq(unittest.TestCase):
    def _run(self, cards_kw=None, wp_kw=None, stmt_kw=None):
        with tempfile.TemporaryDirectory() as tmp:
            t = Path(tmp)
            c, w, s = t / "cards.xlsx", t / "workpaper.xlsx", t / "statement.xlsx"
            _build_cards(c, **(cards_kw or {}))
            _build_workpaper(w, **(wp_kw or {}))
            _build_statement(s, **(stmt_kw or {}))
            buf = io.StringIO()
            with redirect_stdout(buf):
                try:
                    rc = main(["check-eq", "--cards", str(c), "--workpaper", str(w), "--statement", str(s), "--period-end", "2025-12-31", "--compact"])
                except SystemExit as exc:
                    rc = exc.code if isinstance(exc.code, int) else 1
            out = buf.getvalue()
            self.assertNotIn("主体甲", out)
            return rc, json.loads(out)

    def test_positive(self):
        rc, data = self._run()
        self.assertEqual(rc, 0, data)
        self.assertTrue(data["passed"])
        self.assertEqual(data["stats"], {"cards": 3, "active": 2, "blankStatusZero": 1,
                                         "details": 3, "additions": 0, "fullReductions": 1,
                                         "partialReductions": 1, "categoryDifferences": 0})

    def _assert_fail(self, **kwargs):
        rc, data = self._run(**kwargs)
        self.assertNotEqual(rc, 0)
        self.assertFalse(data["passed"])
        self.assertTrue(data.get("failures"))

    def test_duplicate_id(self):
        rows = [("K001", "001", "合成设备A", "设备", 100, 20, 80, "在用"), ("K001", "001", "合成设备C", "设备", 50, 10, 40, "在用")]
        self._assert_fail(cards_kw={"rows": rows})

    def test_one_cent_diff(self):
        self._assert_fail(stmt_kw={"end": 120.01})

    def test_empty_status_with_balance(self):
        rows = [("K001", "001", "合成设备A", "设备", 100, 20, 80, "在用"), ("K003", "003", "合成设备C", "设备", 50, 10, 40, None)]
        self._assert_fail(cards_kw={"rows": rows})

    def test_statement_and_period_error(self):
        self._assert_fail(stmt_kw={"year": "2024年"})

    def test_detail_error(self):
        bad_rows = [
            ("合成设备A", "设备", "001", [100, 0, 0, 90, 10, 10, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 90, 20, 0, 70]),
            ("合成设备B", "设备", "002", [100, 0, 100, 0, 20, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            ("合成设备C", "设备", "003", [100, 0, 50, 50, 20, 0, 10, 10, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 50, 10, 0, 40]),
        ]
        self._assert_fail(wp_kw={"detail_rows": bad_rows})


if __name__ == "__main__":
    unittest.main()
