from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from workpaper_quickfill import auto_run
from workpaper_quickfill.cli import build_parser, dispatch


def _make_mixed_ledger(path: Path) -> None:
    wb = Workbook()
    bs = wb.active
    bs.title = "科目余额表"
    bs.append(["被审计单位：星辰合成科技"])
    bs.append(["截至日期：2026-12-31"])
    bs.append(["科目编码", "科目名称", "", "币种", "期初余额", "期初余额", "本期借方", "本期贷方", "期末余额", "期末余额"])
    bs.append(["科目编码", "科目名称", "辅助核算", "币种", "借方", "贷方", "本期借方", "本期贷方", "借方", "贷方"])
    bs.append(["1002.01", "招商银行", None, "本币", 1000.0, 0.0, 500.0, 200.0, 1300.0, 0.0])
    bs.append(["1002.02", "工商银行", None, "本币", 2000.0, 0.0, 100.0, 50.0, 2050.0, 0.0])
    bs.append(["2202.01", "甲供应商", None, "本币", 0.0, 300.0, 100.0, 250.0, 0.0, 450.0])

    js = wb.create_sheet("序时账")
    js.append(["月", "日", "凭证号", "分录号", "摘要", "科目编码", "科目名称", "辅助项", "币种", "原币", "本币", "原币", "本币"])
    js.append([5, 10, "记-001", 1, "销售货款", "6001.01", "A产品", "", "本币", 0, 0, 800, 800])
    js.append([12, 31, "记-099", 2, "期间损益结转", "6001.01", "A产品", "", "本币", 800, 800, 0, 0])
    js.append([6, 15, "记-002", 3, "计提城建税", "6403.01", "城市维护建设税", "", "本币", 50, 50, 0, 0])
    wb.save(path)


class AutoRunTests(unittest.TestCase):
    def test_scan_ledgers_discovers_metadata_and_rows(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ledger = Path(tmp) / "client.xlsx"
            _make_mixed_ledger(ledger)
            scan = auto_run.scan_ledgers([ledger])
            self.assertEqual(scan["company"], "星辰合成科技")
            self.assertEqual(scan["periodEnd"], "2026-12-31")
            self.assertEqual([r["subject"] for r in scan["balanceRows"]], ["EA", "EA", "FD"])
            j_subjs = sorted(g["subject"] for grp in scan["journalGroups"].values() for g in grp.values())
            self.assertEqual(j_subjs, ["HA", "HC"])

    def test_balance_profile_overflow_refuses_truncation(self) -> None:
        tpl = {
            "code": "XX",
            "name": "XX 合成.xlsx",
            "templateId": "a" * 12,
            "xllErrors": None,
            "layout": {
                "toc": {},
                "tables": {
                    "明细表": {
                        "columns": {"B": "名称", "C": "期初", "D": "借方", "E": "贷方", "F": "期末"},
                        "ranges": [[5, 5, "B,C,D,E", "CDEF借"]],
                        "labels": {},
                    }
                },
            },
        }
        rows = [
            {"path": Path("a.xlsx"), "sheet": "表", "row": 3, "code": "1001.01", "name": "甲", "aux": None},
            {"path": Path("a.xlsx"), "sheet": "表", "row": 4, "code": "1001.02", "name": "乙", "aux": None},
        ]
        profile, _meta, err = auto_run._build_balance_profile(tpl, rows, company=None, period_end=None, allow_xll=False)
        self.assertIsNone(profile)
        self.assertIn("超过模板可写空行", err or "")

    def test_xll_signoff_gate_requires_explicit_flag(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            ledger = root / "client.xlsx"
            _make_mixed_ledger(ledger)
            out_dir = root / "out"
            fake_tpl = {
                "FD": {
                    "code": "FD",
                    "name": "FD 应付账款.xlsx",
                    "templateId": "b" * 12,
                    "path": root / "fd.xlsx",
                    "layout": {"toc": {}, "tables": {}},
                    "sourceKind": "repaired",
                    "status": "repaired_xll",
                    "rank": 2,
                    "xllErrors": [{"location": "审定表!B2", "errorValue": "#NAME?"}],
                }
            }
            with patch.object(auto_run, "resolve_templates", return_value=fake_tpl):
                res = auto_run.run_auto(
                    data_inputs=[ledger],
                    out_dir=out_dir,
                    template_dir=root,
                    codes=["FD"],
                    dry_run=True,
                    signoff_xll=False,
                )
            self.assertFalse(res["passed"])
            self.assertEqual(res["counts"]["red"], 1)
            self.assertIn("--signoff-xll", res["red"][0]["reason"])

    def test_cli_auto_subcommand_parses_cleanly(self) -> None:
        args = build_parser().parse_args([
            "auto", "--data", "client.xlsx", "--out-dir", "out",
            "--codes", "EA,HA", "--standard", "old", "--signoff-xll", "--dry-run", "--compact",
        ])
        self.assertEqual(args.subcommand, "auto")
        self.assertEqual(args.standard, "old")
        self.assertTrue(args.signoff_xll)
        self.assertTrue(args.dry_run)

    def test_multi_row_balance_allocates_label_and_distinct_slots(self) -> None:
        tpl = {
            "code": "EA",
            "name": "EA 货币资金.xlsx",
            "templateId": "c" * 12,
            "xllErrors": None,
            "layout": {
                "toc": {"company": "C2", "periodEnd": "F3"},
                "tables": {
                    "货币资金明细表": {
                        "columns": {"C": "项目或开户行", "E": "期初", "F": "借方", "G": "贷方", "H": "期末"},
                        "ranges": [[7, 7, "C,E,F,G", "EFGH借"], [10, 12, "C,E,F,G", "EFGH借"]],
                        "labels": {"7": "人民币"},
                    }
                },
            },
        }
        rows = [
            {"path": Path("a.xlsx"), "sheet": "余额", "row": 3, "code": "1002.01", "name": "招行", "aux": None},
            {"path": Path("a.xlsx"), "sheet": "余额", "row": 4, "code": "1002.02", "name": "工行", "aux": None},
        ]
        profile, meta, err = auto_run._build_balance_profile(
            tpl, rows, company="测试", period_end="2026-12-31", allow_xll=False
        )
        self.assertIsNone(err)
        assert profile is not None and meta is not None
        self.assertEqual([e["row"] for e in profile["entries"]], [10, 11])
        self.assertEqual(profile["entries"][0]["fields"], {"C": "余额!B3"})
        self.assertEqual(profile["entries"][1]["fields"], {"C": "余额!B4"})
        self.assertEqual(meta["autoSlotAllocated"], 2)


if __name__ == "__main__":
    unittest.main(verbosity=2)
