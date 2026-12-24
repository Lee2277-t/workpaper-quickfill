"""End-to-end zero-amount regression tests and skipped-cell audit counterexamples.

Covers:
- Real full-passed templates (ET balance, HC journal, HC expense) when
  WORKPAPER_TEMPLATE_DIR is set, plus self-contained synthetic equivalents.
- All-zero, offset-to-zero, missing-source rejection, zero quantity, text codes
  with leading zeros, existing non-empty cells, small non-zero decimals, and
  headless/headerless sheets.
- Audit counterexamples proving a skipped zero cell contaminated with an old
  value cannot pass readback/delivery in cells, subject, or expense paths.
- Single vs batch parity and Word merged detail-table zero handling.
"""

from __future__ import annotations

import hashlib
import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook, load_workbook

from workpaper_quickfill.batch_fill import fill_excel_batch
from workpaper_quickfill.errors import _FillError
from workpaper_quickfill.excel_common import _install_checked_workbook
from workpaper_quickfill.excel_fill import _plan_cells, fill_excel
from workpaper_quickfill.expense_fill import fill_expense
from workpaper_quickfill.word_fill import fill_word

from test_excel_fill import _make_source, _make_template, _tools_available
from test_expense_fill import _excel_end_to_end_ready
from test_word_fill import _make_profile as _make_word_profile


def _real_template(filename: str) -> Path | None:
    root = os.environ.get("WORKPAPER_TEMPLATE_DIR")
    if not root:
        return None
    candidate = Path(root) / filename
    return candidate if candidate.is_file() else None


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _write_balance_book(path: Path, rows: list[list[object]]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "余额表"
    ws.append([
        "科目编码", "科目名称", "", "币种",
        "期初余额", "期初余额", "本期借方", "本期贷方", "期末余额", "期末余额",
    ])
    ws.append([
        "科目编码", "科目名称", "", "币种",
        "借方", "贷方", "本期借方", "本期贷方", "借方", "贷方",
    ])
    for row in rows:
        ws.append(row)
    wb.save(path)


def _write_journal_book(path: Path, rows: list[list[object]]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "序时账"
    ws.append([
        None, None, None, None, None, None, None, None, None,
        "借方", "借方", "贷方", "贷方",
    ])
    ws.append([
        "月", "日", "凭证号", "分录号", "摘要", "科目编码", "科目名称", "辅助项",
        "币种", "原币", "本币", "原币", "本币",
    ])
    for row in rows:
        ws.append(row)
    wb.save(path)


def _write_hc_synthetic_template(path: Path) -> None:
    wb = Workbook()
    toc = wb.active
    toc.title = "目录"
    for row in [
        ["目录"],
        ["被审计单位：", None, None, "索引号：", None, "HC"],
        ["项目：", None, "税金及附加", "财务报表截止日/期间：", None, None],
        ["编制人：", None, None, "复核人：", None, None],
        ["日期：", None, None, "日期：", None, None],
    ]:
        toc.append(row)
    ws = wb.create_sheet("审定表")
    for row in [
        [None, "税金及附加审定表"],
        [],
        [],
        [None, "项目", "本期未审数", "审计调整", "重分类调整", "本期审定数", "结构比", "上期审定数"],
        [],
        [None, "消费税"],
        [None, "城市维护建设税"],
        [None, "教育费附加"],
        [None, "资源税"],
        [None, "房产税"],
        [None, "土地使用税"],
        [None, "车船使用税"],
        [None, "印花税"],
        [None, "……"],
        [None, "……"],
        [None, "合计"],
    ]:
        ws.append(row)
    for r in range(6, 16):
        ws[f"F{r}"] = f"=SUM(C{r}:E{r})"
    ws["C16"] = "=ROUND(SUM(C6:C15),2)"
    ws["F16"] = "=ROUND(SUM(F6:F15),2)"
    ws["H16"] = "=ROUND(SUM(H6:H15),2)"
    wb.save(path)


class ZeroE2ETests(unittest.TestCase):
    def test_cells_headless_small_decimals_missing_and_existing_values(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            # 1) Headless template & source: no header row, no left label.
            template = root / "headless_t.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "无表头"
            ws["C5"] = "=SUM(A2:B2)"
            wb.save(template)

            data = root / "headless_d.xlsx"
            dw = Workbook()
            ds = dw.active
            ds.title = "数据"
            ds["A1"] = 0
            ds["B1"] = 0.001
            ds["C1"] = -0.01
            ds["D1"] = "000"
            ds["E1"] = None
            dw.save(data)

            # Without header or explicit type=amount, ambiguous zero is preserved;
            # with explicit type=amount, zero is skipped; tiny non-zero decimals stay.
            profile = {
                "kind": "cells",
                "fixed": [
                    {"sheet": "无表头", "cell": "A2", "source": "数据!A1"},
                    {"sheet": "无表头", "cell": "B2", "source": "数据!A1", "type": "amount"},
                    {"sheet": "无表头", "cell": "A3", "source": "数据!B1", "type": "amount"},
                    {"sheet": "无表头", "cell": "B3", "source": "数据!C1", "type": "amount"},
                    {"sheet": "无表头", "cell": "A4", "source": "数据!D1", "type": "text"},
                ],
            }
            plan = _plan_cells(
                template_path=template, data_path=data, profile=profile, profile_dir=root
            )
            self.assertEqual(plan["skippedZeroAmounts"], 1)
            self.assertEqual(plan["skippedZeroTargets"], [("无表头", 2, 2)])
            written = {(op["cell"], op["value"]) for op in plan["ops"]["无表头"]}
            self.assertIn(("A2", 0), written)
            self.assertNotIn(("B2", 0), written)
            self.assertIn(("A3", 0.001), written)
            self.assertIn(("B3", -0.01), written)
            self.assertIn(("A4", "000"), written)

            # 2) Missing source cannot masquerade as zero-amount success.
            missing_fixed = {
                "kind": "cells",
                "fixed": [{"sheet": "无表头", "cell": "B2", "source": "数据!E1", "type": "amount"}],
            }
            with self.assertRaises(_FillError) as caught:
                _plan_cells(
                    template_path=template, data_path=data, profile=missing_fixed, profile_dir=root
                )
            self.assertEqual(caught.exception.failure_type, "excel_source_value_empty")

            # 3) Empty rows source cannot masquerade as zero-amount success.
            rows_data = root / "rows_empty.xlsx"
            _make_source(rows_data, headers=["名称", "金额"], rows=[[None, None]])
            empty_rows_profile = {
                "kind": "cells",
                "rows": [{
                    "sheet": "无表头",
                    "firstDataRow": 2,
                    "lastDataRow": 4,
                    "columns": {"name": "名称", "amt": "金额"},
                    "map": [
                        {"target": "A", "from": "name", "type": "text"},
                        {"target": "B", "from": "amt", "type": "amount"},
                    ],
                }],
            }
            with self.assertRaises(_FillError) as caught:
                _plan_cells(
                    template_path=template, data_path=rows_data,
                    profile=empty_rows_profile, profile_dir=root,
                )
            self.assertEqual(caught.exception.failure_type, "excel_no_source_rows")

            rows_unmapped = root / "rows_unmapped_only.xlsx"
            _make_source(rows_unmapped, headers=["无关列", "名称", "金额"], rows=[["仅备注", None, None]])
            with self.assertRaises(_FillError) as caught:
                _plan_cells(
                    template_path=template, data_path=rows_unmapped,
                    profile=empty_rows_profile, profile_dir=root,
                )
            self.assertEqual(caught.exception.failure_type, "excel_no_source_rows")

            # 4) Existing non-empty value on a skipped zero target must be rejected
            # even without profile.previous (both fixed and rows modes).
            dirty_template = root / "dirty_t.xlsx"
            dtw = load_workbook(template)
            dtw["无表头"]["B2"] = 666.0
            dtw.save(dirty_template)
            dtw.close()
            with self.assertRaises(_FillError) as caught:
                _plan_cells(
                    template_path=dirty_template, data_path=data,
                    profile={"kind": "cells", "fixed": [
                        {"sheet": "无表头", "cell": "B2", "value": 0, "type": "amount"},
                    ]},
                    profile_dir=root,
                )
            self.assertEqual(caught.exception.failure_type, "excel_target_not_empty")

            zero_rows_data = root / "rows_zero.xlsx"
            _make_source(zero_rows_data, headers=["名称", "金额"], rows=[["甲", 0]])
            with self.assertRaises(_FillError) as caught:
                _plan_cells(
                    template_path=dirty_template, data_path=zero_rows_data,
                    profile=empty_rows_profile, profile_dir=root,
                )
            self.assertEqual(caught.exception.failure_type, "excel_target_not_empty")

    def test_skipped_zero_tampered_old_value_caught_by_readback(self) -> None:
        """Audit counterexample: if a skipped zero cell contains an old value
        in the staged workbook, readback MUST reject delivery."""
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            temp_out = root / "staged.xlsx"
            out_path = root / "delivered.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "审定表"
            ws["C6"] = 123.45
            ws["D6"] = 999.99  # Simulated stale/tampered value in a skipped zero cell
            wb.save(temp_out)

            result = {"fill": {}}
            with self.assertRaises(_FillError) as caught:
                _install_checked_workbook(
                    temp_out,
                    out_path,
                    False,
                    {("审定表", 6, 3): 123.45},
                    result,
                    expected_blank=[("审定表", 6, 4)],
                )
            self.assertEqual(caught.exception.failure_type, "excel_readback_mismatch")
            self.assertIn("审定表!D6", caught.exception.message)
            self.assertFalse(out_path.exists())

            # Counterexample inside full cells pipeline (patch writes stale value into skipped cell).
            template, data, profile_path = root / "t.xlsx", root / "d.xlsx", root / "p.json"
            _make_template(template)
            _make_source(data)
            profile_path.write_text(json.dumps({
                "kind": "cells",
                "fixed": [
                    {"sheet": "明细", "cell": "B2", "value": 0, "type": "amount"},
                    {"sheet": "明细", "cell": "B3", "value": 12.34, "type": "amount"},
                ],
            }), encoding="utf-8")

            def _tampered_patch(cmd, **kwargs):
                out_idx = cmd.index("--output") + 1
                target_out = Path(cmd[out_idx])
                tw = load_workbook(template)
                tw["明细"]["B2"] = 888.88  # Old value injected into skipped zero cell
                tw["明细"]["B3"] = 12.34
                tw.save(target_out)
                tw.close()

                class _Proc:
                    returncode = 0
                    stdout = json.dumps({"ok": True, "writtenCells": 1})
                    stderr = ""
                return _Proc()

            fake_verifier = root / "fake_verifier"
            fake_verifier.mkdir()
            (fake_verifier / "xlsx_fast.py").write_text("", encoding="utf-8")
            (fake_verifier / "audit_verify.py").write_text("", encoding="utf-8")
            with patch("workpaper_quickfill.excel_fill.run_process", side_effect=_tampered_patch):
                res = fill_excel(
                    template=template, data=data, profile=profile_path,
                    out=root / "bad_out.xlsx", verify=False, verifier=fake_verifier,
                )
            self.assertFalse(res["passed"])
            self.assertEqual(res["failures"][0]["type"], "excel_readback_mismatch")
            self.assertIn("明细!B2", res["failures"][0]["message"])
            self.assertFalse((root / "bad_out.xlsx").exists())

    def test_skipped_zero_tampered_old_value_caught_in_subject_pipeline(self) -> None:
        """Audit counterexample for subject path: skipped zero balance cell
        carrying a stale value in temp_out must be rejected before publish."""
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "sub_t.xlsx"
            data = root / "sub_d.xlsx"
            profile_path = root / "sub_p.json"
            out_path = root / "sub_out.xlsx"

            tb = Workbook()
            tb.active.title = "明细表"
            tb.active["F6"] = "=C6+D6-E6"
            tb.save(template)

            _write_balance_book(data, [
                ["1606", "固定资产清理", "", "人民币", 0, 0, 50.25, 0, 50.25, 0],
            ])
            layout = {
                "name": "测试", "code": "ET", "toc": {},
                "tables": {"明细表": {
                    "columns": {"B": "项目", "C": "期初", "D": "借方", "E": "贷方"},
                    "ranges": [[6, 6, "B,C,D,E", "CDEF借"]], "labels": {},
                }},
            }
            profile_path.write_text(json.dumps({
                "kind": "subject", "subject": "ET", "templateId": "abcdef123456",
                "entries": [{"sheet": "明细表", "row": 6, "balance": {"code": "1606", "name": "固定资产清理"}}],
            }), encoding="utf-8")

            def _tampered_runner(cmd, **kwargs):
                class _Proc:
                    def __init__(self, payload):
                        self.returncode = 0
                        self.stdout = json.dumps(payload)
                        self.stderr = ""
                if "-ManifestPath" in cmd:
                    manifest_idx = cmd.index("-ManifestPath") + 1
                    manifest = json.loads(Path(cmd[manifest_idx]).read_text(encoding="utf-8"))
                    jobs_list = manifest["jobs"] if isinstance(manifest, dict) else manifest
                    target_out = Path(jobs_list[0]["outputPath"])
                    tw = load_workbook(template)
                    tw["明细表"]["C6"] = 777.77  # Tampered old value in skipped zero opening cell
                    tw["明细表"]["D6"] = 50.25
                    tw["明细表"]["F6"] = 50.25
                    tw.save(target_out)
                    tw.close()
                    return _Proc({"results": [{
                        "writtenCells": 1, "errorCount": 0, "formulaCount": 1, "elapsedMs": 1,
                    }]})
                # Simulate independent verifier passing so readback guard is tested directly.
                checks = {
                    k: {"checked": True, "passed": True, "failureCount": 0}
                    for k in ("formulaPreservation", "vbaMacro", "excelErrors", "sumRanges",
                              "placeholders", "staleYear", "cutoffTrailingDates", "tieout")
                }
                checks["excelErrors"] = {"checked": True, "passed": True, "errorCount": 0}
                return _Proc({"passed": True, "checks": checks, "failures": [], "warnings": []})

            with patch("workpaper_quickfill.subjects.identify", return_value=("abcdef123456", layout)), \
                 patch("workpaper_quickfill.expense_fill._resolve_powershell", return_value="pwsh"), \
                 patch("workpaper_quickfill.expense_fill._discover_expense_tools",
                       return_value=(root / "audit.py", root / "batch.ps1")), \
                 patch("workpaper_quickfill.expense_fill.run_process", side_effect=_tampered_runner):
                res = fill_expense(
                    template=template, data=data, profile=profile_path,
                    out=out_path, verify=True,
                )
            self.assertFalse(res["passed"])
            self.assertEqual(res["failures"][0]["type"], "excel_readback_mismatch", res["failures"])
            self.assertIn("明细表!C6", res["failures"][0]["message"])
            self.assertFalse(out_path.exists())

    def test_word_merge_detail_zero_edges_and_missing_source(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "merge_tpl.docx"
            doc = Document()
            doc.add_paragraph("客户：示例公司")
            tbl = doc.add_table(rows=2, cols=4)
            tbl.cell(0, 0).text = "编号"
            tbl.cell(0, 1).text = "数量"
            tbl.cell(0, 2).text = "金额"
            tbl.cell(0, 3).text = "说明"
            tbl.cell(1, 0).text = "CODE_PLACEHOLDER"
            tbl.cell(1, 1).text = "QTY_PLACEHOLDER"
            tbl.cell(1, 2).text = "1,000.00"
            tbl.cell(1, 3).text = "NOTE_PLACEHOLDER"
            doc.save(template)

            data = root / "merge_data.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "清单"
            ws.append(["名称", "编号", "数量", "金额", "说明"])
            # Group 1: all-zero amounts (various representations) with leading-zero code & zero qty
            ws.append(["全零客户", "000", 0, 0, "行1"])
            ws.append(["全零客户", "001", 0, "0.00", "行2"])
            ws.append(["全零客户", "002", 0, "-0.00", "行3"])
            ws.append(["全零客户", "003", 0, "¥0.00", "行4"])
            ws.append(["全零客户", "004", 0, "0,000.00", "行5"])
            # Group 2: mixed zero and small non-zero decimals
            ws.append(["混合客户", "010", 0, 0, "零额"])
            ws.append(["混合客户", "011", 5, 0.01, "一分"])
            ws.append(["混合客户", "012", 2, -0.05, "负五分"])
            ws.append(["混合客户", "013", 1, 0.001, "千分之一"])
            wb.save(data)

            profile = root / "merge_profile.json"
            _make_word_profile(profile)
            cfg = json.loads(profile.read_text(encoding="utf-8"))
            cfg["text_rules"] = [
                {"find_text": "示例公司", "column": "名称", "fmt": "text", "enabled": True},
                {"find_text": "CODE_PLACEHOLDER", "column": "编号", "fmt": "text", "enabled": True},
                {"find_text": "QTY_PLACEHOLDER", "column": "数量", "fmt": "integer", "enabled": True},
                {"find_text": "1,000.00", "column": "金额", "fmt": "number_2", "prefix": "¥", "suffix": "元", "enabled": True},
                {"find_text": "NOTE_PLACEHOLDER", "column": "说明", "fmt": "text", "enabled": True},
            ]
            profile.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")

            out_dir = root / "out"
            result = fill_word(
                template=template, data=data, profile=profile,
                out_dir=out_dir, merge_by=["名称"],
            )
            self.assertTrue(result["passed"], result.get("failures"))

            # Verify all-zero customer table: row positions intact, codes & zero qty kept,
            # zero amounts blanked with prefix/suffix stripped and no old "1,000.00" residual.
            all_zero_doc = Document(out_dir / "全零客户.docx")
            rows_z = [[c.text for c in r.cells] for r in all_zero_doc.tables[0].rows[1:]]
            self.assertEqual(rows_z, [
                ["000", "0", "", "行1"],
                ["001", "0", "", "行2"],
                ["002", "0", "", "行3"],
                ["003", "0", "", "行4"],
                ["004", "0", "", "行5"],
            ])

            mixed_doc = Document(out_dir / "混合客户.docx")
            rows_m = [[c.text for c in r.cells] for r in mixed_doc.tables[0].rows[1:]]
            self.assertEqual(rows_m, [
                ["010", "0", "", "零额"],
                ["011", "5", "¥0.01元", "一分"],
                ["012", "2", "¥-0.05元", "负五分"],
                ["013", "1", "¥0.00元", "千分之一"],
            ])

            # Counterexample: missing amount (blank cell) MUST fail, never pass as blank zero.
            missing_data = root / "missing_data.xlsx"
            mb = load_workbook(data)
            mb.active["D2"] = None
            mb.save(missing_data)
            mb.close()
            missing_res = fill_word(
                template=template, data=missing_data, profile=profile,
                out_dir=root / "out_missing", merge_by=["名称"],
            )
            self.assertFalse(missing_res["passed"])
            self.assertFalse((root / "out_missing" / "全零客户.docx").exists())

    @unittest.skipUnless(_tools_available(), "Excel 写入和审核工具不可用")
    def test_single_vs_batch_parity_for_cells_zero_and_mixed(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "t.xlsx"
            data = root / "d.xlsx"
            _make_template(template)
            _make_source(
                data,
                headers=["名称", "金额", "数量", "编号"],
                rows=[
                    ["甲", 0, 0, "000"],
                    ["乙", 0.01, 2, "001"],
                    ["丙", -0.05, 0, "002"],
                ],
            )
            p_zero = root / "p_zero.json"
            p_zero.write_text(json.dumps({
                "kind": "cells",
                "fixed": [{"sheet": "明细", "cell": "B2", "value": 0, "type": "amount"}],
            }), encoding="utf-8")
            p_mix = root / "p_mix.json"
            p_mix.write_text(json.dumps({
                "kind": "cells",
                "rows": [{
                    "sheet": "明细",
                    "firstDataRow": 2,
                    "lastDataRow": 4,
                    "columns": {"name": "名称", "amt": "金额", "qty": "数量", "code": "编号"},
                    "map": [
                        {"target": "A", "from": "name", "type": "text"},
                        {"target": "B", "from": "amt", "type": "amount"},
                        {"target": "C", "from": "qty", "type": "number"},
                        {"target": "D", "from": "code", "type": "text"},
                    ],
                }],
            }), encoding="utf-8")

            s0, s1 = root / "s0.xlsx", root / "s1.xlsx"
            b0, b1 = root / "b0.xlsx", root / "b1.xlsx"
            r_s0 = fill_excel(template=template, data=data, profile=p_zero, out=s0)
            r_s1 = fill_excel(template=template, data=data, profile=p_mix, out=s1)
            r_b = fill_excel_batch([
                {"template": template, "data": data, "profile": p_zero, "out": b0},
                {"template": template, "data": data, "profile": p_mix, "out": b1},
            ])
            self.assertTrue(r_s0["passed"] and r_s1["passed"] and r_b["passed"])
            for single, batched, f_single, f_batch in (
                (r_s0, r_b["results"][0], s0, b0),
                (r_s1, r_b["results"][1], s1, b1),
            ):
                self.assertEqual(single["fill"]["writtenCells"], batched["fill"]["writtenCells"])
                self.assertEqual(
                    single["plan"].get("skippedZeroAmounts"),
                    batched["plan"].get("skippedZeroAmounts"),
                )
                wb_s = load_workbook(f_single, data_only=False)
                wb_b = load_workbook(f_batch, data_only=False)
                try:
                    for sheet in wb_s.sheetnames:
                        for r in range(1, 6):
                            for c in range(1, 6):
                                self.assertEqual(
                                    wb_s[sheet].cell(r, c).value,
                                    wb_b[sheet].cell(r, c).value,
                                    f"{sheet}!R{r}C{c}",
                                )
                finally:
                    wb_s.close()
                    wb_b.close()

    @unittest.skipUnless(_excel_end_to_end_ready(), "需要 Windows + Excel COM + Node + verifier")
    def test_synthetic_hc_expense_offset_zero_and_skipped_readback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            template = root / "hc_tpl.xlsx"
            _write_hc_synthetic_template(template)
            data = root / "hc_cur.xlsx"
            _write_journal_book(data, [
                # 城市维护建设税: non-zero 123.45
                [3, 15, "记-1", 1, "计提城建税", "640301", "税金及附加\\城市维护建设税", "", "人民币", 123.45, 123.45, None, None],
                # 教育费附加: +80.00 and -80.00 offset to exactly 0
                [4, 10, "记-2", 1, "计提教育费附加", "640302", "税金及附加\\教育费附加", "", "人民币", 80.00, 80.00, None, None],
                [5, 10, "记-3", 1, "冲回教育费附加", "640302", "税金及附加\\教育费附加", "", "人民币", None, None, 80.00, 80.00],
                # 印花税: small non-zero decimal 0.01
                [6, 20, "记-4", 1, "计提印花税", "640303", "税金及附加\\印花税", "", "人民币", 0.01, 0.01, None, None],
                # Closing entry skipped
                [12, 31, "记-9", 1, "结转本期损益", "640301", "税金及附加\\城市维护建设税", "", "人民币", None, None, 123.45, 123.45],
            ])
            profile = root / "hc_exp_profile.json"
            profile.write_text(json.dumps({
                "kind": "expense",
                "subject": "6403",
                "toc": {"company": "合成测试公司", "periodEnd": "2025/12/31"},
            }, ensure_ascii=False), encoding="utf-8")

            out_single = root / "hc_single.xlsx"
            out_batch = root / "hc_batch.xlsx"
            res_s = fill_expense(template=template, data=data, profile=profile, out=out_single)
            self.assertTrue(res_s["passed"], res_s.get("failures"))
            res_b = fill_excel_batch([
                {"template": template, "data": data, "profile": profile, "out": out_batch}
            ])
            self.assertTrue(res_b["passed"], res_b)

            for out_file in (out_single, out_batch):
                wb_f = load_workbook(out_file, data_only=False)
                wb_v = load_workbook(out_file, data_only=True)
                try:
                    ws_f = wb_f["审定表"]
                    ws_v = wb_v["审定表"]
                    self.assertEqual(ws_f["C7"].value, 123.45)  # 城建税
                    self.assertIsNone(ws_f["C8"].value)         # 教育费附加 offset to 0 -> blank
                    self.assertEqual(ws_f["C13"].value, 0.01)   # 印花税 small non-zero
                    self.assertEqual(ws_f["C16"].value, "=ROUND(SUM(C6:C15),2)")
                    self.assertAlmostEqual(float(ws_v["C16"].value), 123.46, places=2)
                    self.assertAlmostEqual(float(ws_v["F16"].value), 123.46, places=2)
                finally:
                    wb_f.close()
                    wb_v.close()

    @unittest.skipUnless(_excel_end_to_end_ready(), "需要 Windows + Excel COM + Node + verifier")
    def test_real_full_passed_templates_balance_journal_expense_e2e(self) -> None:
        et_tpl = _real_template("ET 固定资产清理.xlsx")
        hc_tpl = _real_template("HC 税金及附加.xlsx")
        if et_tpl is None or hc_tpl is None:
            self.skipTest("未设置 WORKPAPER_TEMPLATE_DIR 或缺少 ET/HC 真实原版模板")

        et_hash_before = _sha256(et_tpl)
        hc_hash_before = _sha256(hc_tpl)

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)

            # 1) Balance sheet subject (ET): row 6 all-zero, row 7 mixed (opening=0, dr=0.01, cr=0)
            bal_data = root / "bal.xlsx"
            _write_balance_book(bal_data, [
                ["160601", "清理设备甲", "", "人民币", 0, 0, 0, 0, 0, 0],
                ["160602", "清理设备乙", "", "人民币", 0, 0, 0.01, 0, 0.01, 0],
            ])
            et_profile = root / "et_profile.json"
            et_profile.write_text(json.dumps({
                "version": 2,
                "kind": "subject",
                "templateId": "99a7f37e3352",
                "subject": "ET",
                "toc": {"company": "合成验收单位", "periodEnd": "2025/12/31"},
                "verify": {"allowExistingPlaceholders": True},
                "confirm": {
                    "confirmed": True, "mode": "balance", "year": 2025,
                    "periodEnd": "2025-12-31", "currency": "CNY",
                    "unit": "yuan", "balanceLayout": "split", "blankZero": True,
                },
                "entries": [
                    {"sheet": "审定表", "row": 6, "fields": {"B": "B3"},
                     "balance": {"code": "160601", "name": "清理设备甲"}},
                    {"sheet": "审定表", "row": 7, "fields": {"B": "B4"},
                     "balance": {"code": "160602", "name": "清理设备乙"}},
                ],
            }, ensure_ascii=False), encoding="utf-8")

            # 2) Journal subject (HC): row 7 offset to 0 (+50.25/-50.25), row 13 small non-zero 0.01
            jrn_data = root / "jrn.xlsx"
            _write_journal_book(jrn_data, [
                [3, 10, "记-1", 1, "计提城建税", "640301", "税金及附加\\城市维护建设税", "", "人民币", 50.25, 50.25, None, None],
                [4, 10, "记-2", 1, "冲回城建税", "640301", "税金及附加\\城市维护建设税", "", "人民币", None, None, 50.25, 50.25],
                [6, 15, "记-3", 1, "计提印花税", "640303", "税金及附加\\印花税", "", "人民币", 0.01, 0.01, None, None],
                [12, 31, "记-9", 1, "结转本期损益", "640303", "税金及附加\\印花税", "", "人民币", None, None, 0.01, 0.01],
            ])
            hc_jrn_profile = root / "hc_jrn_profile.json"
            hc_jrn_profile.write_text(json.dumps({
                "version": 2,
                "kind": "subject",
                "templateId": "63c79695eac6",
                "subject": "HC",
                "toc": {"company": "合成验收单位", "periodEnd": "2025/12/31"},
                "verify": {"allowExistingPlaceholders": True},
                "confirm": {
                    "confirmed": True, "mode": "journal", "year": 2025,
                    "periodEnd": "2025-12-31", "currency": "CNY",
                    "unit": "yuan", "balanceLayout": "split", "blankZero": True,
                },
                "entries": [
                    {"sheet": "审定表", "row": 7, "journal": {"codes": ["640301"], "direction": "借"}},
                    {"sheet": "审定表", "row": 13, "journal": {"codes": ["640303"], "direction": "借"}},
                ],
            }, ensure_ascii=False), encoding="utf-8")

            # 3) Expense mode (HC, kind=expense): same journal with offset-to-zero + 0.01
            hc_exp_profile = root / "hc_exp_profile.json"
            hc_exp_profile.write_text(json.dumps({
                "kind": "expense",
                "subject": "6403",
                "toc": {"company": "合成验收单位", "periodEnd": "2025/12/31"},
                "verify": {"allowExistingPlaceholders": True},
            }, ensure_ascii=False), encoding="utf-8")

            # Run single jobs
            s_et = root / "s_et.xlsx"
            s_hc_j = root / "s_hc_j.xlsx"
            s_hc_e = root / "s_hc_e.xlsx"
            r_s_et = fill_expense(template=et_tpl, data=bal_data, profile=et_profile, out=s_et, require_tie=True)
            r_s_hj = fill_expense(template=hc_tpl, data=jrn_data, profile=hc_jrn_profile, out=s_hc_j, require_tie=True)
            r_s_he = fill_expense(template=hc_tpl, data=jrn_data, profile=hc_exp_profile, out=s_hc_e, require_tie=True)
            for label, res in (("ET-bal", r_s_et), ("HC-jrn", r_s_hj), ("HC-exp", r_s_he)):
                self.assertTrue(res["passed"], f"{label}: {res.get('failures')}")

            # Run the exact same 3 jobs via fill_excel_batch and verify parity
            b_et = root / "b_et.xlsx"
            b_hc_j = root / "b_hc_j.xlsx"
            b_hc_e = root / "b_hc_e.xlsx"
            r_batch = fill_excel_batch([
                {"template": et_tpl, "data": bal_data, "profile": et_profile, "out": b_et, "requireTie": True},
                {"template": hc_tpl, "data": jrn_data, "profile": hc_jrn_profile, "out": b_hc_j, "requireTie": True},
                {"template": hc_tpl, "data": jrn_data, "profile": hc_exp_profile, "out": b_hc_e, "requireTie": True},
            ])
            self.assertTrue(r_batch["passed"], r_batch)

            for single, batched in zip((r_s_et, r_s_hj, r_s_he), r_batch["results"]):
                self.assertEqual(single["fill"]["writtenCells"], batched["fill"]["writtenCells"])
                self.assertEqual(
                    single["plan"].get("skippedZeroAmounts"),
                    batched["plan"].get("skippedZeroAmounts"),
                )

            # Cell-by-cell readback checks on both single and batch outputs
            for f_et in (s_et, b_et):
                wb_f = load_workbook(f_et, data_only=False)
                wb_v = load_workbook(f_et, data_only=True)
                try:
                    ws_f, ws_v = wb_f["审定表"], wb_v["审定表"]
                    self.assertEqual(ws_f["B6"].value, "清理设备甲")
                    self.assertIsNone(ws_f["C6"].value)
                    self.assertIsNone(ws_f["D6"].value)
                    self.assertIsNone(ws_f["E6"].value)
                    self.assertEqual(ws_f["B7"].value, "清理设备乙")
                    self.assertIsNone(ws_f["C7"].value)
                    self.assertEqual(ws_f["D7"].value, 0.01)
                    self.assertIsNone(ws_f["E7"].value)
                    self.assertAlmostEqual(float(ws_v["F6"].value or 0), 0.0, places=2)
                    self.assertAlmostEqual(float(ws_v["F7"].value), 0.01, places=2)
                finally:
                    wb_f.close()
                    wb_v.close()

            for f_hc in (s_hc_j, b_hc_j, s_hc_e, b_hc_e):
                wb_f = load_workbook(f_hc, data_only=False)
                wb_v = load_workbook(f_hc, data_only=True)
                try:
                    ws_f, ws_v = wb_f["审定表"], wb_v["审定表"]
                    self.assertIsNone(ws_f["C7"].value)       # 城建税 offset to 0 -> blank
                    self.assertEqual(ws_f["C13"].value, 0.01)  # 印花税 small non-zero
                    self.assertAlmostEqual(float(ws_v["F7"].value or 0), 0.0, places=2)
                    self.assertAlmostEqual(float(ws_v["F13"].value), 0.01, places=2)
                    self.assertAlmostEqual(float(ws_v["C16"].value), 0.01, places=2)
                finally:
                    wb_f.close()
                    wb_v.close()

            # Missing-source counterexamples on real templates must fail.
            missing_bal = root / "missing_bal.xlsx"
            _write_balance_book(missing_bal, [
                ["160601", "清理设备甲", "", "人民币", None, None, None, None, None, None],
                ["160602", "清理设备乙", "", "人民币", 0, 0, 0.01, 0, 0.01, 0],
            ])
            r_miss_bal = fill_expense(
                template=et_tpl, data=missing_bal, profile=et_profile,
                out=root / "miss_et.xlsx", dry_run=True,
            )
            self.assertFalse(r_miss_bal["passed"])

            missing_jrn = root / "missing_jrn.xlsx"
            _write_journal_book(missing_jrn, [
                [3, 10, "记-1", 1, "缺金额", "640301", "税金及附加-城市维护建设税", "", "人民币", None, None, None, None],
                [6, 15, "记-3", 1, "计提印花税", "640303", "税金及附加-印花税", "", "人民币", 0.01, 0.01, None, None],
            ])
            r_miss_jrn = fill_expense(
                template=hc_tpl, data=missing_jrn, profile=hc_jrn_profile,
                out=root / "miss_hc.xlsx", dry_run=True,
            )
            self.assertFalse(r_miss_jrn["passed"])

        # Original templates strictly untouched.
        self.assertEqual(_sha256(et_tpl), et_hash_before)
        self.assertEqual(_sha256(hc_tpl), hc_hash_before)


if __name__ == "__main__":
    unittest.main(verbosity=2)
