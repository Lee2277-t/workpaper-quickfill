"""Coverage and safety checks for the registered 2024 subject templates."""

import json
import re
import tempfile
import unittest
from collections import Counter
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from workpaper_quickfill import subjects as subject_module
from workpaper_quickfill.cli import build_parser, dispatch
from workpaper_quickfill.expense_fill import fill_expense


class SubjectTests(unittest.TestCase):
    ACCEPTANCE_STATUSES = ("full-passed", "blocked", "sample-written", "registered")

    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.base = Path(tmp.name)
        self.args = {k: self.base / v for k, v in [
            ("template", "t.xlsx"), ("data", "d.xlsx"), ("profile", "p.json"), ("out", "out.xlsx")
        ]}
        b = Workbook()
        b.active.title = "明细表"
        b.active["F6"] = "=C6-D6+E6"
        b.save(self.args["template"])
        self.layout = {"name": "测试", "code": "FG", "toc": {}, "tables": {
            "明细表": {"columns": {"B": "项目", "C": "期初", "D": "借方", "E": "贷方"},
                    "ranges": [[6, 6, "B,C,D,E", "CDEF贷"]], "labels": {}}
        }}
        self.entry = {"sheet": "明细表", "row": 6, "balance": {"code": "2221", "name": "应交税费"}}
        self.profile = {"kind": "subject", "subject": "FG", "templateId": "abcdef123456",
                        "entries": [self.entry]}
        self.book = Workbook()
        self.ws = self.book.active
        self.ws.append(["科目编码", "科目名称", "", "币种", "期初余额", "期初余额",
                        "本期借方", "本期贷方", "期末余额", "期末余额"])
        self.ws.append(["科目编码", "科目名称", "", "币种", "借方", "贷方",
                        "本期借方", "本期贷方", "借方", "贷方"])
        self.ws.append([2221, "应交税费", "", "人民币", None, 100, 30, 40, None, 110])

    def run_fill(self, dry=True, require_tie=False):
        self.book.save(self.args["data"])
        self.args["profile"].write_text(json.dumps(self.profile), "utf8")
        with patch("workpaper_quickfill.subjects.identify", return_value=("abcdef123456", self.layout)):
            return fill_expense(**self.args, dry_run=dry, require_tie=require_tie)

    def raw_plan(self):
        self.book.save(self.args["data"])
        from workpaper_quickfill.subjects import build_plan
        with patch("workpaper_quickfill.subjects.identify", return_value=("abcdef123456", self.layout)):
            return build_plan(self.args["template"], self.args["data"], self.profile,
                              self.profile.get("toc") or {})

    @staticmethod
    def valid_confirm(mode="balance", **overrides):
        confirm = {
            "confirmed": True,
            "mode": mode,
            "year": 2026,
            "periodEnd": "2026-12-31",
            "currency": "CNY",
            "unit": "yuan",
            "balanceLayout": "split",
            "blankZero": True,
        }
        confirm.update(overrides)
        return confirm

    def confirm_profile(self, mode="balance", **overrides):
        self.profile["version"] = 2
        self.profile["confirm"] = self.valid_confirm(mode, **overrides)
        return self.profile

    def assert_subject_invalid(self, result, message=None):
        self.assertFalse(result["passed"])
        self.assertEqual(result["exitCode"], 2)
        self.assertTrue(result["failures"])
        failure = result["failures"][0]
        self.assertEqual(failure["type"], "subject_invalid", failure)
        text = failure["message"]
        for leaked in ("应交税费", "100", "110", "30", "40"):
            self.assertNotIn(leaked, text)
        if message is not None:
            self.assertIn(message, text)
        return text

    def prepare_journal(self):
        self.ws.delete_rows(1, 3)
        self.ws.append(["月", "日", "凭证号", "分录号", "摘要", "科目编码", "科目名称", "辅助项",
                        "币种", "原币", "本币", "原币", "本币"])
        for summary, dr, cr in [("收入", None, 20.10), ("冲回", 2, None), ("结转损益", 18.1, None)]:
            self.ws.append([1, 1, "1", 1, summary, "600101", "主营", "", "人民币", dr, dr, cr, cr])
        self.layout["code"] = self.profile["subject"] = "HA"
        self.layout["toc"] = {"periodEnd": "D1"}
        self.layout["tables"]["明细表"].update(journal={"column": "C", "check": "F", "rows": [6]})
        del self.entry["balance"]
        self.entry["journal"] = {"codes": ["600101"], "direction": "贷"}

    def test_zero_balance_cells_skipped_but_totals_still_checked(self):
        self.ws["G3"] = 0
        self.ws["J3"] = 140
        plan = self.raw_plan()
        self.assertEqual(plan["skippedZeroAmounts"], 1)
        self.assertEqual(plan["cellCount"], 2)
        self.assertEqual([c["col"] for c in plan["jobs"][0]["plan"][0]["cells"]], [2, 4])
        self.assertEqual(plan["totals"][0]["cents"], 14000)
        self.ws["J3"] = 140.01
        self.assertFalse(self.run_fill()["passed"])

    def test_zero_only_balance_distinct_from_missing_amounts(self):
        for col in "EFGHIJ":
            self.ws[col + "3"] = 0
        result = self.run_fill()
        self.assertTrue(result["passed"], result["failures"])
        self.assertEqual(result["fill"]["plannedCells"], 0)
        self.assertEqual(result["plan"]["skippedZeroAmounts"], 3)
        self.assertEqual(result["plan"]["totalChecks"], 1)
        for col in "EFGHIJ":
            self.ws[col + "3"] = None
        self.assertFalse(self.run_fill()["passed"])

    def test_zero_journal_net_retains_period_and_check(self):
        self.prepare_journal()
        self.ws["K3"] = 20.10
        self.profile["toc"] = {"periodEnd": "2026/12/31"}
        plan = self.raw_plan()
        self.assertEqual([job["sheet"] for job in plan["jobs"]], ["目录"])
        self.assertEqual(plan["totals"][0]["cents"], 0)
        self.assertEqual(plan["current"]["periodChecked"], 3)

    def test_zero_field_preserves_identifier(self):
        del self.entry["balance"]
        self.entry["fields"] = {"B": "A3", "C": "F3"}
        self.ws["F3"] = "-0.00"
        self.ws["A3"] = "000"
        plan = self.raw_plan()
        self.assertEqual(plan["cellCount"], 1)
        self.assertEqual(plan["jobs"][0]["plan"][0]["cells"][0]["value"], "000")

    def test_coverage(self):
        result, rc = dispatch(build_parser().parse_args(["subjects"]))
        self.assertEqual(rc, 0)
        self.assertEqual(len(result["templates"]), 130)
        self.assertEqual(len({i["code"] for i in result["templates"]}), 109)
        from workpaper_quickfill.subjects import catalog
        sources = json.loads((Path(__file__).resolve().parents[1] / "docs/subject_sources.json").read_text("utf8"))
        self.assertEqual({i["name"] for i in result["templates"]},
                         {s for v in sources.values() for s in v["sources"]})
        for layout in catalog().values():
            self.assertTrue(layout["tables"])
            self.assertIn(layout["name"], sources[layout["code"]]["sources"])
            for tab in layout["tables"].values():
                self.assertTrue(tab["ranges"])
                for low, high, cols, roll in tab["ranges"]:
                    self.assertTrue(0 < low <= high)
                    self.assertTrue(set(cols.split(",")) <= tab["columns"].keys())
                    if roll:
                        self.assertTrue(set(roll[:3]) <= set(cols.split(",")))
                        self.assertNotIn(roll[3], cols.split(","))

    @staticmethod
    def acceptance_manifest():
        root = Path(__file__).resolve().parents[1]
        return json.loads(
            (root / "workpaper_quickfill/subject_acceptance.json").read_text("utf8")
        )

    def test_tier1_wave2_registrations_preserve_existing_layouts(self):
        catalog = subject_module.catalog()
        ft_key = "e7818a49c3e96ee9a541c6fe781fc2f0832c6beabe0a3690db75baf7cbe61319"
        hq_key = "3d7fb6eebbe87d0fdfde63c6f05ca266e0c2ad9de53759404bd59bf86c71056f"
        eh_key = "8c30a69e9434dd65f7e67bfd6a09ce060c9c84d7da123eaa75a77aed7fde9cf8"
        ei2_key = "4792c8830f3fb51bdabe755b47a6c08ad866a80e7ae158d7af0ec1d5b7843560"
        ei4_key = "0dcd438dda1ded9de773bdd1c63ece4aa46b0c6e1202e08745b00a76430d148c"
        eq_key = "139c45f0ee7ab0f1be022b871ddde1fc36fdd6b23ce1794314c4cd499fa28964"
        for key in (ft_key, hq_key, eh_key, ei2_key, ei4_key, eq_key):
            self.assertIn(key, catalog)

        ft_tables = catalog[ft_key]["tables"]
        self.assertEqual(
            ft_tables["递延收益－奖励积分审核记录"],
            {
                "columns": {"C": "发生额"},
                "ranges": [[14, 14, "C", ""], [21, 21, "C", ""]],
                "labels": {"14": "本期增加", "21": "本期减少"},
            },
        )
        self.assertEqual(
            ft_tables["明细表"]["ranges"],
            [[6, 8, "B,C,D,F,G,H,J,L,M,N,S,U", "FGHI贷"]],
        )

        hq_table = catalog[hq_key]["tables"]["审定表"]
        self.assertEqual(
            set(hq_table["columns"]), {"D", "E", "F", "J", "Q", "I", "K"}
        )
        for column, label in {
            "D": "本期未审数",
            "E": "审计调整",
            "F": "重分类调整",
            "J": "上期审定数",
            "Q": "变动原因分析及取得的支持性文件说明",
        }.items():
            self.assertEqual(hq_table["columns"][column], label)
        self.assertEqual(hq_table["columns"]["I"], "本期利润金额")
        self.assertEqual(hq_table["columns"]["K"], "上期利润金额")
        self.assertEqual(
            hq_table["ranges"],
            [[6, 11, "D,E,F,J,Q", ""], [4, 4, "I,K", ""]],
        )
        self.assertEqual(
            hq_table["labels"],
            {
                "6": "被套期项目累计公允价值变动转入当期损益的金额",
                "7": "现金流量套期储备转入当期损益的金额",
                "4": "利润总额",
            },
        )
        self.assertEqual(
            hq_table["journal"],
            {"column": "D", "check": "G", "rows": [6, 7, 8, 9, 10, 11]},
        )

        eh_tables = catalog[eh_key]["tables"]
        self.assertEqual(
            eh_tables["期后交易检查"],
            {
                "columns": {"D": "期后回款金额"},
                "ranges": [[28, 28, "D", ""]],
                "labels": {"28": "其他应收款期后回款总额"},
            },
        )
        self.assertIn("其他应收款审定表", eh_tables)
        self.assertIn("其他应收明细表", eh_tables)

        ei2_tables = catalog[ei2_key]["tables"]
        self.assertEqual(
            ei2_tables["从关联方采购的尚未使用（或出售）的原材料"],
            {"columns": {"D": "数量"}, "ranges": [[9, 11, "D", ""]], "labels": {}},
        )
        self.assertEqual(
            ei2_tables["原材料采购细节测试-从凭证到合同"],
            {
                "columns": {"C": "本期发生额"},
                "ranges": [[24, 24, "C", ""]],
                "labels": {"24": "本期发生额"},
            },
        )
        self.assertEqual(
            ei2_tables["原材料采购细节测试-从合同到凭证"],
            {
                "columns": {"C": "本期发生额"},
                "ranges": [[24, 24, "C", ""]],
                "labels": {"24": "本期发生额"},
            },
        )
        self.assertIn("原材料明细表", ei2_tables)

        ei4_tables = catalog[ei4_key]["tables"]
        self.assertEqual(
            ei4_tables["从关联方采购的尚未使用（或出售）的库存商品"],
            {"columns": {"D": "数量"}, "ranges": [[9, 11, "D", ""]], "labels": {}},
        )
        self.assertEqual(
            ei4_tables["外购库存商品细节测试-从凭证到合同"],
            {
                "columns": {"C": "本期发生额"},
                "ranges": [[24, 24, "C", ""]],
                "labels": {"24": "本期发生额"},
            },
        )
        self.assertEqual(
            ei4_tables["外购库存商品细节测试-从合同到凭证"],
            {
                "columns": {"C": "本期发生额"},
                "ranges": [[24, 24, "C", ""]],
                "labels": {"24": "本期发生额"},
            },
        )
        self.assertIn("库存商品明细表", ei4_tables)

        eq_tables = catalog[eq_key]["tables"]
        self.assertEqual(
            eq_tables["固定资产审定表"],
            {
                "columns": {"N": "审定数"},
                "ranges": [[7, 13, "N", ""]],
                "labels": {
                    "7": "房屋及建筑物",
                    "8": "机器设备",
                    "9": "运输工具",
                    "10": "办公设备",
                    "11": "电子设备",
                    "12": "酒店业家具",
                    "13": "土地资产",
                },
            },
        )
        self.assertIn("固定资产、累计折旧、减值准备明细表", eq_tables)

        new_tables = (
            ft_tables["递延收益－奖励积分审核记录"],
            hq_table,
            eh_tables["期后交易检查"],
            ei2_tables["从关联方采购的尚未使用（或出售）的原材料"],
            ei2_tables["原材料采购细节测试-从凭证到合同"],
            ei2_tables["原材料采购细节测试-从合同到凭证"],
            ei4_tables["从关联方采购的尚未使用（或出售）的库存商品"],
            ei4_tables["外购库存商品细节测试-从凭证到合同"],
            ei4_tables["外购库存商品细节测试-从合同到凭证"],
            eq_tables["固定资产审定表"],
        )
        wave2_ranges = [
            range_spec
            for table in new_tables
            for range_spec in table["ranges"]
            if not (table is hq_table and range_spec == [6, 11, "D,E,F,J,Q", ""])
        ]
        cell_count = sum(
            (high - low + 1) * len(columns.split(","))
            for low, high, columns, _roll in wave2_ranges
        )
        self.assertEqual(cell_count, 22)

    def test_tier1_remaining_six_registrations_and_field_plans(self):
        from workpaper_quickfill.errors import _FillError
        from workpaper_quickfill.subjects import build_plan

        catalog = subject_module.catalog()
        keys = {
            "EL": "51ba6094e4e521c4e48e8ea3028bea571b754e919467c1fd62f1f6cded3c3757",
            "KJ": "0651fda2f9e5c022a6fac1626a4db90f1ce4fab08334b7e8d3217a7c44e2633a",
            "KF": "4d331f1f9b83eee8c69c3062f7905f97193bff663fabd356a532d55c69cf3876",
            "EI3": "7ff5d838416f8900b102c1ba554783b5add7299f77a7387cb76e653959b38b6b",
            "FY": "50c5db04f11d05727671cb64860f727f046087d8316c47071536bbf6923f5d2c",
            "EI5": "cc48a98be49d0bdc63b8d57558631b03f1b9c3ce0ffc2dd751f838689f2ec03e",
        }
        for code in ("EL", "KJ", "KF", "EI3", "FY", "EI5"):
            self.assertIn(keys[code], catalog)

        el_table = catalog[keys["EL"]]["tables"]["可供出售金融资产减值分析及测试2"]
        self.assertEqual(el_table["ranges"], [[15, 15, "H", ""], [20, 20, "B,C,D,E,F,G,H,L", ""]])
        self.assertEqual(
            el_table["columns"],
            {
                "B": "适用税率",
                "C": "债务总额",
                "D": "资本总额",
                "E": "债务成本率Kd",
                "F": "无风险报酬率Rf",
                "G": "β系数",
                "H": "增长率/平均风险股票必要报酬率Rm",
                "L": "税率调整",
            },
        )
        self.assertEqual(el_table["labels"], {"15": "预计未来现金净流量（税前）", "20": "加权平均资金成本"})

        kj_table = catalog[keys["KJ"]]["tables"]["可收回金额测试表"]
        self.assertEqual(kj_table["ranges"], [[16, 16, "H", ""], [21, 21, "B,C,D,E,F,G,H,L", ""]])
        self.assertEqual(kj_table["columns"]["E"], "债务成本率Kd")
        self.assertEqual(kj_table["columns"]["H"], "增长率/市场平均收益率Rm")
        self.assertEqual(kj_table["labels"], {"16": "现金净流量（税前）", "21": "加权平均资金成本"})

        kf_table = catalog[keys["KF"]]["tables"]["摊销测算"]
        self.assertEqual(kf_table["ranges"], [[5, 14, "F", ""]])
        self.assertEqual(kf_table["columns"], {"F": "摊销期限"})
        self.assertEqual(kf_table["labels"], {"5": "合同1", "6": "合同2", "7": "合同3"})

        ei3_layout = catalog[keys["EI3"]]
        ei3_table = ei3_layout["tables"]["制造费用月度发生额明细表及分析"]
        self.assertEqual(ei3_table["ranges"], [[21, 21, "B,C,D,E,F,G,H,I,J,K,L,M", ""]])
        self.assertEqual(sorted(ei3_table["columns"]), list("BCDEFGHIJKLM"))
        for column in "BCDEFGHIJKLM":
            self.assertIn("上期发生额", ei3_table["columns"][column])
            self.assertTrue(subject_module._is_amount_title(ei3_table["columns"][column]))
        self.assertEqual(ei3_table["labels"], {"21": "上期发生额"})
        self.assertIn("生产成本明细表", ei3_layout["tables"])
        self.assertIn("本期投产及产出情况", ei3_layout["tables"])
        self.assertEqual(
            ei3_layout["tables"]["生产成本明细表"]["ranges"],
            [[7, 13, "A,B,C,D,E,G,I,J,L,N,P", "CDEF借"],
             [16, 22, "A,B,C,D,E,G,I,J,L,N,P", "CDEF借"]],
        )

        fy_table = catalog[keys["FY"]]["tables"]["函证结果汇总表"]
        self.assertEqual(fy_table["ranges"], [[6, 17, "C", ""]])
        self.assertEqual(fy_table["columns"], {"C": "函证金额"})
        self.assertTrue(subject_module._is_amount_title("函证金额"))

        ei5_tables = catalog[keys["EI5"]]["tables"]
        self.assertEqual(
            ei5_tables["从关联方采购的尚未使用（或出售）的周转材料"],
            {"columns": {"D": "数量"}, "ranges": [[9, 11, "D", ""]], "labels": {}},
        )
        self.assertEqual(
            ei5_tables["周转材料分析比较表"],
            {"columns": {"O": "实际单耗"}, "ranges": [[6, 15, "O", ""]], "labels": {}},
        )
        self.assertIn("周转材料明细表", ei5_tables)
        self.assertIn("周转材料数量金额明细-来自于存货管理模块", ei5_tables)

        # Zero-decimal ratios must not be coerced through the cents check.
        for code in ("EL", "KJ"):
            layout = catalog[keys[code]]
            table = layout["tables"][
                "可供出售金融资产减值分析及测试2" if code == "EL" else "可收回金额测试表"
            ]
            for column in table["columns"]:
                self.assertFalse(subject_module._is_amount_title(table["columns"][column]))

        def plan_for(layout, template_id, entries, source):
            template = self.base / "fields_template.xlsx"
            Workbook().save(template)
            data = self.base / "fields_source.xlsx"
            book = Workbook()
            ws = book.active
            ws.title = "来源"
            for address, value in source.items():
                ws[address] = value
            book.save(data)
            profile = {
                "kind": "subject",
                "subject": layout["code"],
                "templateId": template_id,
                "source": {"sheet": "来源"},
                "entries": entries,
            }
            with patch("workpaper_quickfill.subjects.identify", return_value=(template_id, layout)):
                return build_plan(template, data, profile, {})

        el_layout = catalog[keys["EL"]]
        el_plan = plan_for(
            el_layout,
            keys["EL"][:12],
            [
                {"sheet": "可供出售金融资产减值分析及测试2", "row": 15, "fields": {"H": "A1"}},
                {
                    "sheet": "可供出售金融资产减值分析及测试2",
                    "row": 20,
                    "fields": {"B": "A2", "C": "A3", "D": "A4", "E": "A5", "F": "A6", "G": "A7", "H": "A8", "L": "A9"},
                },
            ],
            {
                "A1": 0.0435, "A2": 0.15, "A3": 1.15, "A4": 0.045, "A5": 0.045,
                "A6": 0.0435, "A7": 1.15, "A8": 0.0435, "A9": 0.01,
            },
        )
        self.assertTrue(el_plan["ok"])
        self.assertEqual(el_plan["cellCount"], 9)

        kj_layout = catalog[keys["KJ"]]
        kj_plan = plan_for(
            kj_layout,
            keys["KJ"][:12],
            [
                {"sheet": "可收回金额测试表", "row": 16, "fields": {"H": "A1"}},
                {
                    "sheet": "可收回金额测试表",
                    "row": 21,
                    "fields": {"B": "A2", "C": "A3", "D": "A4", "E": "A5", "F": "A6", "G": "A7", "H": "A8", "L": "A9"},
                },
            ],
            {
                "A1": 0.0435, "A2": 0.15, "A3": 1.15, "A4": 0.045, "A5": 0.045,
                "A6": 0.0435, "A7": 1.15, "A8": 0.0435, "A9": 0.01,
            },
        )
        self.assertTrue(kj_plan["ok"])
        self.assertEqual(kj_plan["cellCount"], 9)

        kf_layout = catalog[keys["KF"]]
        kf_plan = plan_for(
            kf_layout,
            keys["KF"][:12],
            [{"sheet": "摊销测算", "row": 5, "fields": {"F": "A1"}}],
            {"A1": 12.5},
        )
        self.assertTrue(kf_plan["ok"])
        self.assertEqual(kf_plan["cellCount"], 1)

        ei5_layout = catalog[keys["EI5"]]
        ei5_plan = plan_for(
            ei5_layout,
            keys["EI5"][:12],
            [
                {"sheet": "从关联方采购的尚未使用（或出售）的周转材料", "row": 9, "fields": {"D": "A1"}},
                {"sheet": "周转材料分析比较表", "row": 6, "fields": {"O": "A2"}},
            ],
            {"A1": 2.5, "A2": 0.75},
        )
        self.assertTrue(ei5_plan["ok"])
        self.assertEqual(ei5_plan["cellCount"], 2)

        ei3_fields = "BCDEFGHIJKLM"
        ei3_source = {f"A{index + 1}": 100.01 + index for index in range(12)}
        ei3_plan = plan_for(
            ei3_layout,
            keys["EI3"][:12],
            [{"sheet": "制造费用月度发生额明细表及分析", "row": 21,
              "fields": {column: f"A{index + 1}" for index, column in enumerate(ei3_fields)}}],
            ei3_source,
        )
        self.assertTrue(ei3_plan["ok"])
        self.assertEqual(ei3_plan["cellCount"], 12)
        with self.assertRaises(_FillError) as ctx:
            plan_for(
                ei3_layout,
                keys["EI3"][:12],
                [{"sheet": "制造费用月度发生额明细表及分析", "row": 21,
                  "fields": {column: f"A{index + 1}" for index, column in enumerate(ei3_fields)}}],
                {**ei3_source, "A1": 100.001},
            )
        self.assertIn("金额精度不符合分", str(ctx.exception))

        fy_layout = catalog[keys["FY"]]
        fy_plan = plan_for(
            fy_layout,
            keys["FY"][:12],
            [{"sheet": "函证结果汇总表", "row": 6, "fields": {"C": "A1"}}],
            {"A1": 100.5},
        )
        self.assertTrue(fy_plan["ok"])
        with self.assertRaises(_FillError) as ctx:
            plan_for(
                fy_layout,
                keys["FY"][:12],
                [{"sheet": "函证结果汇总表", "row": 6, "fields": {"C": "A1"}}],
                {"A1": 100.505},
            )
        self.assertIn("金额精度不符合分", str(ctx.exception))

    def test_acceptance_manifest_covers_catalog(self):
        manifest = self.acceptance_manifest()
        catalog = subject_module.catalog()
        templates = manifest["templates"]
        self.assertEqual(list(templates), list(catalog))
        self.assertEqual(len(templates), 130)
        statuses = Counter()
        for key, record in templates.items():
            item = catalog[key]
            self.assertEqual(record["templateId"], key[:12])
            self.assertEqual(record["code"], item["code"])
            self.assertEqual(record["name"], item["name"])
            self.assertIn(record["status"], self.ACCEPTANCE_STATUSES)
            self.assertIs(record["sampleWritten"], True)
            self.assertEqual(record["evidence"]["sample"], "docs/subject-coverage.md")
            self.assertEqual(record["evidence"]["date"], "2026-12-20")
            sample = record["sample"]
            self.assertIn(sample["sourceType"], {"余额表", "序时账", "指定来源格"})
            for field in ("readbackCells", "formulas", "recalcErrors"):
                self.assertIsInstance(sample[field], int)
                self.assertGreaterEqual(sample[field], 0)
            delivery = record["fullDelivery"]
            if delivery is not None:
                self.assertIs(delivery["attempted"], True)
                self.assertIsInstance(delivery["passed"], bool)
                self.assertEqual(delivery["passed"], record["status"] == "full-passed")
            if record["status"] == "blocked":
                self.assertTrue(record["blockedReason"])
            else:
                self.assertIsNone(record["blockedReason"])
            statuses[record["status"]] += 1
        counts = {status: statuses.get(status, 0) for status in self.ACCEPTANCE_STATUSES}
        self.assertEqual(counts, dict(zip(self.ACCEPTANCE_STATUSES, (23, 107, 0, 0))))
        self.assertEqual(sum(r["sample"]["readbackCells"] for r in templates.values()), 316)
        self.assertEqual(sum(r["sample"]["formulas"] for r in templates.values()), 123963)
        self.assertEqual(sum(1 for r in templates.values()
                             if r["sample"]["recalcErrors"] > 0), 105)
        self.assertEqual(sum(1 for r in templates.values()
                             if r["sample"]["recalcErrors"] == 0), 25)
        self.assertEqual(sum(1 for r in templates.values() if r["fullDelivery"]), 26)
        self.assertEqual(sum(1 for r in templates.values() if r["fullDelivery"] is None), 104)
        summary = manifest["summary"]
        self.assertEqual(summary["total"], 130)
        self.assertEqual(summary["statusCounts"], counts)
        self.assertEqual(summary["sampleWritten"], 130)
        self.assertEqual(summary["sampleReadbackCells"], 316)
        self.assertEqual(summary["sampleFormulas"], 123963)
        self.assertEqual(summary["sampleRecalcErrors"],
                         {"filesWithErrors": 105, "filesWithoutErrors": 25})
        self.assertEqual(summary["fullDelivery"],
                         {"attempted": 26, "passed": 23, "failed": 3})
        self.assertEqual(manifest["statusOrder"], list(self.ACCEPTANCE_STATUSES))

    def test_acceptance_known_templates(self):
        templates = self.acceptance_manifest()["templates"]
        by_name = {record["name"]: record for record in templates.values()}
        full_passed = (
            "ET 固定资产清理.xlsx", "HC 税金及附加.xlsx", "JA 舞弊风险评估及应对.xlsx",
            "EA5 银行询证函回函完整性核对表.xlsx", "EJ 一年内到期的非流动资产.xlsx",
            "FI 应付股利.xlsx", "FK 一年内到期的非流动负债.xlsx", "FR 递延所得税负债.xlsx", "JB 对法律法规的考虑.xlsx",
            "JD 关联方及关联方交易.xlsx", "JD6 关联方及关联交易附注（上市）.xlsx",
            "JD6-4 关联方及关联交易附注（国企）.xlsx", "JG 会计估计（包括公允价值会计估计）.xlsx",
            "JS 对环境事项的考虑.xlsx", "JU 非货币性资产交换.xlsx", "JV 债务重组.xlsx",
            "EY 商誉.xlsx", "KA 递延所得税资产.xlsx",
            "I 现金流量表.xlsx", "EF 应收利息（新准则）.xlsx", "EF 应收利息（旧准则）.xlsx",
            "EG-应收股利（新准则）.xlsx", "EG. 应收股利（旧准则）.xlsx",
        )
        for name in full_passed:
            record = by_name[name]
            self.assertEqual(record["status"], "full-passed", name)
            self.assertEqual(record["sample"]["recalcErrors"], 0, name)
            self.assertIs(record["fullDelivery"]["attempted"], True, name)
            self.assertIs(record["fullDelivery"]["passed"], True, name)
        ei3 = by_name["EI3 生产成本.xlsx"]
        self.assertEqual(ei3["status"], "blocked")
        self.assertEqual(ei3["sample"]["recalcErrors"], 13)
        self.assertIs(ei3["fullDelivery"]["attempted"], True)
        self.assertIs(ei3["fullDelivery"]["passed"], False)
        self.assertIn("求和范围", ei3["blockedReason"])
        self.assertIn("完整交付被拦截", " ".join(ei3["knownIssues"]))
        zero = [r for r in templates.values() if r["sample"]["recalcErrors"] == 0]
        self.assertEqual(len(zero), 25)
        self.assertEqual(sorted(r["name"] for r in zero
                                if r["status"] == "full-passed"), sorted(full_passed))
        self.assertEqual(sum(1 for r in zero if r["status"] == "sample-written"), 0)
        blocked = {r["code"]: r for r in zero if r["status"] == "blocked"}
        self.assertEqual(set(blocked), {"HN", "JE"})
        for code, record in blocked.items():
            self.assertIn("Excel 错误" if code == "JE" else "求和范围", record["blockedReason"])
            self.assertIs(record["fullDelivery"]["passed"], False)

    def test_acceptance_sample_counts_match_coverage_table(self):
        root = Path(__file__).resolve().parents[1]
        rows = {}
        pattern = re.compile(
            r"^\| (?P<label>.+?) \| (?P<source>.+?) \| (?P<tables>\d+) "
            r"\| (?P<cells>\d+) \| (?P<formulas>[\d,]+) \| (?P<errors>\d+) \| .+ \|$"
        )
        for line in (root / "docs/subject-coverage.md").read_text("utf8").splitlines():
            match = pattern.match(line)
            if match:
                rows[match["label"]] = match
        self.assertEqual(len(rows), 130)
        templates = self.acceptance_manifest()["templates"]
        self.assertEqual(len(templates), 130)
        for record in templates.values():
            row = rows[record["name"][: -len(".xlsx")]]
            sample = record["sample"]
            self.assertEqual(sample["sourceType"], row["source"])
            self.assertEqual(sample["registeredTables"], int(row["tables"]))
            self.assertEqual(sample["readbackCells"], int(row["cells"]))
            self.assertEqual(sample["formulas"], int(row["formulas"].replace(",", "")))
            self.assertEqual(sample["recalcErrors"], int(row["errors"]))

    def test_acceptance_document_lists_all_templates(self):
        root = Path(__file__).resolve().parents[1]
        document = (root / "docs/subject-acceptance.md").read_text("utf8")
        self.assertIn("0 个重算错误不等于完整通过", document)
        pattern = re.compile(
            r"^\| (?P<id>[0-9a-f]{12}) \| (?P<code>[^|]+) \| (?P<name>[^|]+) "
            r"\| (?P<status>[^|]+) \| (?P<evidence>.*) \|$"
        )
        rows = {}
        for line in document.splitlines():
            match = pattern.match(line)
            if match:
                rows[match["id"]] = match
        self.assertEqual(len(rows), 130)
        templates = self.acceptance_manifest()["templates"]
        for record in templates.values():
            row = rows[record["templateId"]]
            self.assertEqual(row["code"], record["code"])
            self.assertEqual(row["name"], record["name"])
            self.assertEqual(row["status"], record["status"])
            self.assertIn(f"重算错误 {record['sample']['recalcErrors']}", row["evidence"])
            if record["fullDelivery"] is None:
                self.assertIn("未运行完整交付", row["evidence"])
            elif record["fullDelivery"]["passed"]:
                self.assertIn("完整交付通过", row["evidence"])
            else:
                self.assertIn("完整交付被拦截", row["evidence"])
        self.assertEqual(
            Counter(row["status"] for row in rows.values()),
            Counter(self.acceptance_manifest()["summary"]["statusCounts"]),
        )

    def test_describe_reports_acceptance_status(self):
        result, rc = dispatch(build_parser().parse_args(["subjects"]))
        self.assertEqual(rc, 0)
        acceptance = result["acceptance"]
        self.assertEqual(acceptance["manifest"], "loaded")
        self.assertEqual(acceptance["total"], 130)
        self.assertEqual(acceptance["statusCounts"],
                         {"full-passed": 23, "blocked": 107,
                          "sample-written": 0, "registered": 0})
        self.assertEqual(acceptance["sampleWritten"], 130)
        self.assertEqual(acceptance["sampleReadbackCells"], 316)
        self.assertEqual(acceptance["sampleFormulas"], 123963)
        self.assertEqual(acceptance["sampleRecalcErrors"],
                         {"filesWithErrors": 105, "filesWithoutErrors": 25})
        self.assertEqual(acceptance["fullDelivery"],
                         {"attempted": 26, "passed": 23, "failed": 3})
        by_name = {item["name"]: item for item in result["templates"]}
        self.assertEqual(len(by_name), 130)
        for name in ("ET 固定资产清理.xlsx", "HC 税金及附加.xlsx",
                     "JA 舞弊风险评估及应对.xlsx"):
            self.assertEqual(by_name[name]["status"], "full-passed", name)
        self.assertEqual(by_name["EI3 生产成本.xlsx"]["status"], "blocked")
        self.assertEqual(
            Counter(item["status"] for item in result["templates"]),
            Counter(acceptance["statusCounts"]),
        )
        self.assertEqual(set(result["templates"][0]),
                         {"templateId", "code", "name", "balance", "journal", "status"})

    def test_describe_template_includes_acceptance_record(self):
        catalog = subject_module.catalog()
        key, layout = next(
            (k, v) for k, v in catalog.items() if v["name"] == "ET 固定资产清理.xlsx"
        )
        with patch("workpaper_quickfill.subjects.identify",
                   return_value=(key[:12], layout)):
            result, rc = dispatch(build_parser().parse_args(
                ["subjects", "--template", str(self.args["template"])]))
        self.assertEqual(rc, 0)
        self.assertEqual(result["templateId"], key[:12])
        self.assertEqual(result["code"], "ET")
        self.assertEqual(result["formulaPreflight"]["ifCurlyQuoteLocations"], [])
        self.assertIsNone(result["blankRecalcErrors"])
        self.assertIn("guidance", result)
        self.assertIn("tables", result)
        record = result["acceptance"]
        self.assertEqual(record["status"], "full-passed")
        self.assertEqual(record["templateId"], key[:12])
        self.assertIs(record["fullDelivery"]["attempted"], True)
        self.assertIs(record["fullDelivery"]["passed"], True)

    def test_returned_evidence_does_not_mutate_later_queries(self):
        key, layout = next((k, v) for k, v in subject_module.catalog().items()
                           if v["name"] == "EA 货币资金（新准则）.xlsx")
        with patch.object(subject_module, "identify", return_value=(key[:12], layout)):
            first = subject_module.describe(self.args["template"])
            first["acceptance"]["sample"]["recalcErrors"] = -1
            first["blankRecalcErrors"].clear()
            second = subject_module.describe(self.args["template"])
        self.assertGreater(second["acceptance"]["sample"]["recalcErrors"], 0)
        self.assertTrue(second["blankRecalcErrors"])

    def test_subject_preflight_locates_formula_without_changing_acceptance(self):
        key, layout = next((k, v) for k, v in subject_module.catalog().items()
                           if v["name"] == "EA 货币资金（新准则）.xlsx")
        book = Workbook()
        book.active.title = "样本量"
        book.active["E30"] = '=IF(D28="高",1,””)'
        book.active["H35"] = '=IF(F35="是",INDEX((#REF!),1,1)," ")'
        book.save(self.args["template"])
        with patch.object(subject_module, "identify", return_value=(key[:12], layout)):
            result, rc = dispatch(build_parser().parse_args(
                ["subjects", "--template", str(self.args["template"])]))
        self.assertEqual(rc, 0)
        self.assertEqual(result["formulaPreflight"]["ifCurlyQuoteLocations"], ["样本量!E30"])
        self.assertEqual(result["formulaPreflight"]["brokenReferenceLocations"], ["样本量!H35"])
        self.assertEqual(
            result["formulaPreflight"]["brokenReferenceBreakdown"],
            {
                "actualErrorLocations": [],
                "latentLocations": ["样本量!H35"],
            },
        )
        self.assertEqual(result["acceptance"]["status"], "blocked")

    def test_blank_recalculation_report_matches_verified_versions(self):
        from scripts.blank_report import render_report

        root = Path(__file__).resolve().parents[1]
        evidence = json.loads((root / "workpaper_quickfill/blank_errors.json").read_text("utf8"))
        blocked = {k for k, item in self.acceptance_manifest()["templates"].items()
                   if item["status"] == "blocked"}
        self.assertTrue(blocked.issubset(set(evidence)))
        catalog = subject_module.catalog()
        self.assertEqual({catalog[k]["code"] for k in set(evidence) - blocked},
                         {"EY", "KA", "I", "EF", "EG"})
        counts = Counter(error for row in evidence.values() for error in row.values())
        self.assertEqual(counts, {"#DIV/0!": 719, "#NAME?": 218, "#VALUE!": 138,
                                  "#REF!": 84, "#N/A": 14, "#NUM!": 1})
        self.assertEqual((root / "docs/blank-review.md").read_text("utf8"),
                         render_report(evidence, catalog))

    def test_blank_recalculation_evidence_is_version_specific(self):
        key, layout = next((k, v) for k, v in subject_module.catalog().items()
                           if v["name"] == "EA 货币资金（新准则）.xlsx")
        args = build_parser().parse_args(["subjects", "--template", str(self.args["template"])])
        with patch.object(subject_module, "identify", return_value=(key[:12], layout)):
            result, rc = dispatch(args)
            self.assertEqual(rc, 0)
            errors = result["blankRecalcErrors"]
            self.assertEqual(len(errors), 3)
            self.assertEqual(errors["银行存款细节性测试样本量确定及结果评估底稿!E30"], "#NAME?")
            for evidence in (None, {}):
                with patch.object(subject_module, "lookup_blank_errors", return_value=evidence) as lookup:
                    result, rc = dispatch(args)
                    lookup.assert_called_once_with(key)
                    self.assertEqual(rc, 0)
                    self.assertEqual(result["blankRecalcErrors"], evidence)
                    self.assertEqual(result["acceptance"]["status"], "blocked")
            with patch.object(subject_module, "lookup_blank_errors", side_effect=ValueError("bad data")):
                result, rc = dispatch(args)
                self.assertNotEqual(rc, 0)
                self.assertEqual(result["failures"][0]["type"], "subject_invalid")

    def test_missing_or_unknown_acceptance_is_not_a_pass(self):
        missing = self.base / "absent.json"
        with patch.object(subject_module, "_acceptance_path", return_value=missing):
            result, rc = dispatch(build_parser().parse_args(["subjects"]))
        self.assertEqual(rc, 0)
        self.assertEqual(result["acceptance"]["manifest"], "missing")
        self.assertEqual(result["acceptance"]["statusCounts"],
                         {"full-passed": 0, "blocked": 0,
                          "sample-written": 0, "registered": 130})
        self.assertEqual({item["status"] for item in result["templates"]},
                         {"registered"})
        catalog = subject_module.catalog()
        key, layout = next(
            (k, v) for k, v in catalog.items()
            if v["name"] == "JA 舞弊风险评估及应对.xlsx"
        )
        with patch.object(subject_module, "_acceptance_path", return_value=missing), \
                patch("workpaper_quickfill.subjects.identify",
                      return_value=(key[:12], layout)):
            result, rc = dispatch(build_parser().parse_args(
                ["subjects", "--template", str(self.args["template"])]))
        self.assertEqual(rc, 0)
        self.assertEqual(result["acceptance"]["status"], "registered")
        self.assertEqual(result["acceptance"]["sample"],
                         None)

        manifest = self.acceptance_manifest()
        path = self.base / "acceptance.json"
        missing_entry = json.loads(json.dumps(manifest))
        removed = next(k for k, r in missing_entry["templates"].items()
                       if r["name"] == "ET 固定资产清理.xlsx")
        missing_entry["templates"].pop(removed)
        path.write_text(json.dumps(missing_entry, ensure_ascii=False), "utf8")
        with patch.object(subject_module, "_acceptance_path", return_value=path):
            result, rc = dispatch(build_parser().parse_args(["subjects"]))
        self.assertEqual(rc, 0)
        self.assertEqual(result["acceptance"]["manifest"], "loaded")
        self.assertEqual(result["acceptance"]["statusCounts"]["registered"], 1)
        self.assertEqual(result["acceptance"]["fullDelivery"]["attempted"], 25)
        by_name = {item["name"]: item for item in result["templates"]}
        self.assertEqual(by_name["ET 固定资产清理.xlsx"]["status"], "registered")

        unknown = json.loads(json.dumps(manifest))
        first = next(iter(unknown["templates"]))
        unknown["templates"][first]["status"] = "fully-verified"
        path.write_text(json.dumps(unknown, ensure_ascii=False), "utf8")
        with patch.object(subject_module, "_acceptance_path", return_value=path):
            result, rc = dispatch(build_parser().parse_args(["subjects"]))
        self.assertEqual(rc, 2)
        self.assertFalse(result["passed"])
        self.assertEqual(result["failures"][0]["type"], "subject_invalid")
        self.assertIn("状态未知", result["failures"][0]["message"])

        overstated = json.loads(json.dumps(manifest))
        row = next(r for r in overstated["templates"].values()
                   if r["name"] == "EI3 生产成本.xlsx")
        row["status"] = "full-passed"
        path.write_text(json.dumps(overstated, ensure_ascii=False), "utf8")
        with patch.object(subject_module, "_acceptance_path", return_value=path):
            result, rc = dispatch(build_parser().parse_args(["subjects"]))
        self.assertEqual(rc, 2)
        self.assertFalse(result["passed"])
        self.assertEqual(result["failures"][0]["type"], "subject_invalid")

    def test_invalid_source_and_template(self):
        for location, value in [("J3", 110.01), ("G3", "#N/A"), ("F3", "=10*10"),
                                ("E1", "期末余额"), ("D3", "美元"), ("G3", 30.001)]:
            old = self.ws[location].value
            self.ws[location] = value
            self.assertEqual(self.run_fill()["exitCode"], 2, location)
            self.ws[location] = old
        self.ws.append([2221, "应交税费", "", "人民币", None, 100, 30, 40, None, 110])
        self.assertFalse(self.run_fill()["passed"])
        self.assertFalse(self.args["out"].exists())
        _, rc = dispatch(build_parser().parse_args(["subjects", "--template", str(self.args["template"])]))
        self.assertEqual(rc, 2)

    def test_auxiliary_must_match_unique_record(self):
        self.ws["C1"] = self.ws["C2"] = "辅助核算"
        self.ws["C3"] = "甲"
        self.ws.append([2221, "应交税费", "乙", "人民币", None, 90, 30, 40, None, 100])
        self.assertFalse(self.run_fill()["passed"])
        self.entry["balance"]["aux"] = "乙"
        self.assertTrue(self.run_fill()["passed"])
        self.entry["fields"] = {"B": "C3"}
        self.assertFalse(self.run_fill()["passed"])
        self.entry["fields"] = {"B": "C4"}
        self.assertTrue(self.run_fill()["passed"])
        self.entry["balance"]["aux"] = "丙"
        self.assertFalse(self.run_fill()["passed"])

    def test_duplicate_or_protected_target(self):
        self.assertTrue(self.run_fill()["passed"])
        for col, ref in [("C", "G3"), ("F", "G3"), ("B", "I3")]:
            self.entry["fields"] = {col: ref}
            self.assertEqual(self.run_fill()["exitCode"], 2)
        self.entry["fields"] = {"B": "B3"}
        self.assertEqual(self.run_fill()["plan"]["cellCount"], 4)
        self.profile["templateId"] = "wrong"
        self.assertFalse(self.run_fill()["passed"])

    def test_explicit_field_plan_does_not_allow_disabled_audit(self):
        self.entry.pop("balance")
        self.entry["fields"] = {"B": "B3", "C": "F3"}
        self.assertEqual(self.run_fill()["plan"]["cellCount"], 2)
        r = fill_expense(**self.args, verify=False)
        self.assertEqual(r["exitCode"], 2)
        self.assertFalse(self.args["out"].exists())
        self.entry["fields"]["C"] = "B3"
        self.assertFalse(self.run_fill()["passed"])

    def test_journal(self):
        self.prepare_journal()
        self.profile["toc"] = {"periodEnd": "2026/12/31"}
        r = self.run_fill()
        self.assertTrue(r["passed"], r["failures"])
        self.assertEqual(r["plan"]["current"]["closingSkipped"], 1)
        self.ws["E4"] = "期间损益结转"
        self.assertTrue(self.run_fill()["passed"])
        self.ws["E4"] = "结转待核对"
        self.assertFalse(self.run_fill()["passed"])

    def test_journal_requires_and_checks_period(self):
        self.prepare_journal()
        self.profile["toc"] = {}
        self.assertFalse(self.run_fill()["passed"])
        self.profile["toc"] = {"periodEnd": "2026/01/31"}
        r = self.run_fill()
        self.assertTrue(r["passed"], r["failures"])
        checks = {item["key"]: item for item in r["plan"]["coverage"]["checks"]}
        self.assertEqual(checks["period_upper_bound"]["status"], "passed")
        self.assertEqual(checks["period_upper_bound"]["rowsChecked"], 3)
        self.assertEqual(checks["period_year"]["status"], "not_evaluated")
        self.ws["A4"] = "1月"
        self.ws["B4"] = 1.0
        self.assertTrue(self.run_fill()["passed"])
        self.ws["A4"] = 1
        self.ws["B4"] = 1
        self.ws["A4"] = 2
        self.assertFalse(self.run_fill()["passed"])
        self.ws["A4"] = 1
        self.profile["toc"] = {"periodEnd": "2026/02/30"}
        self.assertFalse(self.run_fill()["passed"])
        self.profile["toc"] = {"periodEnd": "20260131"}
        self.assertTrue(self.run_fill()["passed"])
        self.profile["toc"] = {"periodEnd": "202611"}
        self.assertFalse(self.run_fill()["passed"])
        self.profile["toc"] = {"periodEnd": "2026123"}
        self.assertFalse(self.run_fill()["passed"])

    def test_money_column_titles_force_numeric_values(self):
        self.ws["F3"] = "1,234.56"
        self.ws["G3"] = "是"
        money_titles = [
            "期初余额", "期末余额", "审定金额", "期初调整金额", "账面余额",
            "审计调整", "重分类调整", "企业调整", "本期增加", "本期减少",
            "利息调整", "租赁付款额", "面值", "账面净值", "企业重分类后的未审报表数",
        ]
        non_money_titles = ["期初余额（数量）", "本金保障", "本年数", "利息支付方式"]
        columns = {"B": "项目"}
        fields = {}
        for index, title in enumerate(money_titles + non_money_titles, start=3):
            letter = get_column_letter(index)
            columns[letter] = title
            fields[letter] = "F3" if index < 3 + len(money_titles) else "G3"
        self.layout = {"name": "金额类型", "code": "FG", "toc": {}, "tables": {"明细表": {
            "columns": columns,
            "ranges": [[6, 6, ",".join(columns), ""]], "labels": {}}}}
        self.profile["entries"] = [{"sheet": "明细表", "row": 6, "fields": fields}]
        plan = self.raw_plan()
        cells = [cell for job in plan["jobs"] for row in job["plan"] for cell in row["cells"]]
        by_col = {cell["col"]: cell for cell in cells}
        for offset, title in enumerate(money_titles):
            col = 2 + offset
            self.assertEqual(by_col[col]["value"], 1234.56, title)
            self.assertFalse(by_col[col]["text"], title)
        for offset, title in enumerate(non_money_titles):
            col = 2 + len(money_titles) + offset
            self.assertEqual(by_col[col], {"col": col, "value": "是", "text": True}, title)

    def test_plan_coverage_lists_unevaluated_scope(self):
        r = self.run_fill()
        self.assertTrue(r["passed"], r["failures"])
        coverage = r["plan"]["coverage"]
        self.assertEqual(coverage["scope"], "plan")
        self.assertEqual(coverage["mode"], "balance")
        self.assertEqual(coverage["selectedRows"], 1)
        self.assertEqual(coverage["tables"], ["明细表"])
        statuses = {item["key"]: item["status"] for item in coverage["checks"]}
        self.assertEqual(statuses["template_fingerprint"], "passed")
        self.assertEqual(statuses["ledger_row_tieout"], "passed")
        self.assertEqual(statuses["label_semantics"], "not_evaluated")
        self.assertEqual(statuses["post_fill_recalculation"], "not_evaluated")

    def test_v1_profile_has_no_confirmation(self):
        for version in (None, 1):
            if version is None:
                self.profile.pop("version", None)
            else:
                self.profile["version"] = version
            plan = self.raw_plan()
            self.assertNotIn("confirmation", plan)
            checks = {item["key"]: item for item in plan["coverage"]["checks"]}
            self.assertEqual(checks["period_scope"]["status"], "not_evaluated")
            self.assertNotIn("accepted", checks["period_scope"])
            self.assertNotIn("acceptedBy", checks["period_scope"])
            result = self.run_fill()
            self.assertTrue(result["passed"], result["failures"])

        self.prepare_journal()
        self.profile.pop("version", None)
        self.profile["toc"] = {"periodEnd": "2026/12/31"}
        plan = self.raw_plan()
        self.assertNotIn("confirmation", plan)
        checks = {item["key"]: item for item in plan["coverage"]["checks"]}
        self.assertNotIn("accepted", checks["period_year"])
        self.assertNotIn("acceptedBy", checks["period_year"])

    def test_v2_confirm_plan_and_coverage(self):
        self.confirm_profile()
        plan = self.raw_plan()
        self.assertEqual(plan["confirmation"], {
            "version": 2,
            "mode": "balance",
            "year": 2026,
            "periodEnd": "2026-12-31",
            "currency": "CNY",
            "unit": "yuan",
            "balanceLayout": "split",
            "blankZero": True,
        })
        checks = {item["key"]: item for item in plan["coverage"]["checks"]}
        self.assertEqual(checks["period_scope"]["status"], "not_evaluated")
        self.assertIs(checks["period_scope"]["accepted"], True)
        self.assertEqual(checks["period_scope"]["acceptedBy"], "confirm.periodEnd")
        self.assertEqual(checks["ledger_row_tieout"]["status"], "passed")
        result = self.run_fill()
        self.assertTrue(result["passed"], result["failures"])

        for period_end in ("20261231", "2026/12/31", "2026-12-31", "2026.12.31", "2026年12月31日"):
            self.confirm_profile(currency="人民币", periodEnd=period_end)
            confirmation = self.raw_plan()["confirmation"]
            self.assertEqual(confirmation["periodEnd"], "2026-12-31", period_end)
            self.assertEqual(confirmation["currency"], "人民币")
            self.assertTrue(self.run_fill()["passed"], period_end)

        self.entry.pop("balance")
        self.entry["fields"] = {"B": "B3"}
        self.confirm_profile(mode="fields")
        plan = self.raw_plan()
        self.assertEqual(plan["confirmation"]["mode"], "fields")
        checks = {item["key"]: item for item in plan["coverage"]["checks"]}
        self.assertEqual(checks["period_scope"]["status"], "not_evaluated")
        self.assertIs(checks["period_scope"]["accepted"], True)
        self.assertEqual(checks["period_scope"]["acceptedBy"], "confirm.periodEnd")
        self.assertTrue(self.run_fill()["passed"])

    def test_v2_journal_confirm_accepts_period_year(self):
        self.prepare_journal()
        self.profile["toc"] = {"periodEnd": "2026/12/31"}
        self.confirm_profile(mode="journal")
        plan = self.raw_plan()
        self.assertEqual(plan["confirmation"]["mode"], "journal")
        self.assertEqual(plan["confirmation"]["periodEnd"], "2026-12-31")
        checks = {item["key"]: item for item in plan["coverage"]["checks"]}
        self.assertEqual(checks["period_year"]["status"], "not_evaluated")
        self.assertIs(checks["period_year"]["accepted"], True)
        self.assertEqual(checks["period_year"]["acceptedBy"], "confirm.year")
        self.assertEqual(checks["period_upper_bound"]["status"], "passed")
        result = self.run_fill()
        self.assertTrue(result["passed"], result["failures"])

        self.profile["toc"] = {"periodEnd": "2025/12/31"}
        self.assert_subject_invalid(self.run_fill(), "同一日期")
        self.profile["toc"] = {"periodEnd": "2026/12/31"}
        self.assertTrue(self.run_fill()["passed"])

    def test_v2_profile_version_and_confirm_contract(self):
        self.profile["version"] = 2
        self.assert_subject_invalid(self.run_fill(), "必须提供 confirm")

        self.profile["confirm"] = self.valid_confirm()
        self.profile["version"] = 1
        self.assert_subject_invalid(self.run_fill(), "不允许 confirm")
        del self.profile["version"]
        self.assert_subject_invalid(self.run_fill(), "不允许 confirm")
        self.profile["version"] = 2

        for bad in (3, 0, "2", 2.0, True, None, [], {}):
            self.profile["version"] = bad
            self.assert_subject_invalid(self.run_fill(), "profile.version")
        self.profile["version"] = 2

        for key in ("templateSha256", "layoutHash", "acceptedUnresolved"):
            self.profile[key] = "x"
            self.assert_subject_invalid(self.run_fill(), "未支持的字段")
            del self.profile[key]
        self.assertTrue(self.run_fill()["passed"])

        self.profile["version"] = 1
        del self.profile["confirm"]
        self.profile["templateSha256"] = "x"
        self.assert_subject_invalid(self.run_fill(), "未支持的字段")

    def test_v2_confirm_mode_must_match_entries(self):
        for wrong_mode in ("journal", "fields"):
            self.confirm_profile(mode=wrong_mode)
            self.assert_subject_invalid(self.run_fill(), "模式")
        for invalid_mode in ("", "other", None, ["balance"]):
            self.confirm_profile(mode=invalid_mode)
            self.assert_subject_invalid(self.run_fill(), "confirm.mode")

    def test_v2_confirm_field_contract(self):
        base = self.valid_confirm()
        self.profile["version"] = 2
        for key in ("confirmed", "mode", "year", "periodEnd", "currency", "unit",
                    "balanceLayout", "blankZero"):
            self.profile["confirm"] = {
                name: value for name, value in base.items() if name != key
            }
            self.assert_subject_invalid(self.run_fill(), "缺少字段")
        self.profile["confirm"] = dict(base, note="x")
        self.assert_subject_invalid(self.run_fill(), "未支持的字段")

        for key, value in [
            ("confirmed", False), ("confirmed", "true"), ("confirmed", 1),
            ("year", 1899), ("year", 10000), ("year", True), ("year", "2026"), ("year", 2026.0),
            ("periodEnd", None), ("periodEnd", "2026/02/30"), ("periodEnd", "2025/12/31"),
            ("currency", "USD"), ("currency", "元"), ("currency", None),
            ("unit", "thousand"), ("unit", "千元"), ("unit", None),
            ("balanceLayout", "signed"), ("balanceLayout", None),
            ("blankZero", False), ("blankZero", "true"), ("blankZero", 1), ("blankZero", None),
        ]:
            self.profile["confirm"] = dict(base, **{key: value})
            self.assert_subject_invalid(self.run_fill())

        self.profile["confirm"] = base
        self.assertTrue(self.run_fill()["passed"])

    def test_v2_confirm_toc_period_end_must_match(self):
        self.layout["toc"] = {"periodEnd": "D1"}
        self.confirm_profile()
        self.profile["toc"] = {"periodEnd": "2026/12/31"}
        plan = self.raw_plan()
        self.assertEqual(plan["confirmation"]["periodEnd"], "2026-12-31")
        checks = {item["key"]: item for item in plan["coverage"]["checks"]}
        self.assertIs(checks["period_scope"]["accepted"], True)
        self.assertTrue(self.run_fill()["passed"])

        for toc_period_end in ("2025/12/31", "2026/12/30", "2026/13/01", "2026/02/30"):
            self.profile["toc"] = {"periodEnd": toc_period_end}
            self.assert_subject_invalid(self.run_fill())
        self.profile["toc"] = {"periodEnd": "20261231"}
        self.assertTrue(self.run_fill()["passed"])

    def test_require_tie_blocks_unconfirmed_plan_until_confirmed(self):
        blocked = self.run_fill(require_tie=True)
        self.assertFalse(blocked["passed"])
        self.assertEqual(blocked["exitCode"], 1)
        self.assertIn(
            "subject_not_tied", [item["type"] for item in blocked["failures"]]
        )
        self.assertIn("partial", blocked["failures"][0]["message"])
        assessment = blocked["assessment"]
        self.assertTrue(assessment["strict"])
        self.assertFalse(assessment["tied"])
        self.assertEqual(assessment["phase"], "plan")
        self.assertEqual(assessment["status"], "attention_required")
        scope = next(
            step
            for step in assessment["steps"]
            if step["id"].endswith(".coverage.period_scope")
        )
        self.assertTrue(scope["required"])
        self.assertEqual(scope["status"], "not_evaluated")

        relaxed = self.run_fill()
        self.assertTrue(relaxed["passed"], relaxed["failures"])
        self.assertEqual(relaxed["assessment"]["status"], "clean")
        self.assertFalse(relaxed["assessment"]["tied"])

        self.confirm_profile()
        allowed = self.run_fill(require_tie=True)
        self.assertTrue(allowed["passed"], allowed["failures"])
        self.assertEqual(allowed["exitCode"], 0)
        assessment = allowed["assessment"]
        self.assertTrue(assessment["strict"])
        self.assertEqual(assessment["status"], "clean")
        self.assertFalse(assessment["tied"])
        self.assertTrue(assessment["consistent"])
        self.assertEqual(allowed["plan"]["confirmation"]["mode"], "balance")
        scope = next(
            item
            for item in allowed["plan"]["coverage"]["checks"]
            if item["key"] == "period_scope"
        )
        self.assertTrue(scope["accepted"])
        self.assertEqual(scope["acceptedBy"], "confirm.periodEnd")

    def test_profile_require_tie_flag_and_validation(self):
        self.profile["verify"] = {"requireTie": True}
        blocked = self.run_fill()
        self.assertFalse(blocked["passed"])
        self.assertEqual(blocked["exitCode"], 1)
        self.assertTrue(blocked["assessment"]["strict"])
        self.assertIn(
            "subject_not_tied", [item["type"] for item in blocked["failures"]]
        )

        self.confirm_profile()
        allowed = self.run_fill()
        self.assertTrue(allowed["passed"], allowed["failures"])
        self.assertEqual(allowed["exitCode"], 0)
        self.assertEqual(allowed["assessment"]["status"], "clean")

        self.profile["verify"] = {"requireTie": "true"}
        invalid = self.run_fill()
        self.assertFalse(invalid["passed"])
        self.assertEqual(invalid["exitCode"], 2)
        self.assertIn(
            "excel_expense_profile_invalid",
            [item["type"] for item in invalid["failures"]],
        )

    def test_require_tie_non_dry_blocks_unconfirmed_plan_before_write(self):
        import sys
        tests_dir = str(Path(__file__).resolve().parent)
        if tests_dir not in sys.path:
            sys.path.insert(0, tests_dir)
        from test_expense_fill import _excel_end_to_end_ready
        if not _excel_end_to_end_ready():
            self.skipTest("Excel end-to-end tools required")
        out = self.args["out"]
        result = self.run_fill(False, require_tie=True)
        self.assertFalse(result["passed"])
        self.assertEqual(result["exitCode"], 1)
        self.assertIn(
            "subject_not_tied", [item["type"] for item in result["failures"]]
        )
        self.assertIn("plan 阶段", result["failures"][0]["message"])
        self.assertEqual(result["assessment"]["phase"], "plan")
        self.assertTrue(result["assessment"]["strict"])
        self.assertEqual(result["assessment"]["status"], "attention_required")
        self.assertFalse(out.exists())

    def test_com_balance(self):
        import sys
        tests_dir = str(Path(__file__).resolve().parent)
        if tests_dir not in sys.path:
            sys.path.insert(0, tests_dir)
        from test_expense_fill import _excel_end_to_end_ready
        if not _excel_end_to_end_ready():
            self.skipTest("Desktop Excel required")
        r = self.run_fill(False)
        self.assertTrue(r["passed"], r["failures"])
        self.assertEqual(r["fill"]["verifiedTotals"], 1)
        sheet = load_workbook(self.args["out"], data_only=True).active
        self.assertEqual([sheet[c].value for c in ["C6", "D6", "E6", "F6"]], [100, 30, 40, 110])
