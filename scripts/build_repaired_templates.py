#!/usr/bin/env python3
"""Build a surgically repaired working copy of the 2024 template library.

Original templates are strictly read-only. Every repaired copy is written to
``--out-dir`` with byte-level XML edits (preserving styles, merges, validations,
and macros), and verified against original SHA-256 fingerprints.

Usage:
  python -B scripts/build_repaired_templates.py \
      --template-dir "<原版2024模板库>" \
      --out-dir "<修订版副本目录>" \
      --report-out "<脱敏报告.json>"
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from workpaper_quickfill import subjects
from workpaper_quickfill.quote_repair import _formula_nodes, _workbook_part, _worksheet_parts
from workpaper_quickfill.template_repair import CellFormulaPatch, repair_template_copy


def _find_toc_row(wb, keywords: tuple[str, ...]) -> tuple[str, int] | None:
    if "目录" not in wb.sheetnames:
        return None
    ws = wb["目录"]
    for r in range(1, ws.max_row + 1):
        row_text = " ".join(str(ws.cell(r, c).value or "") for c in range(1, 5))
        if any(kw in row_text for kw in keywords):
            # Locate the index column (usually D, or C in FA) containing DocId formula.
            for col_idx, col_letter in ((4, "D"), (3, "C")):
                val = ws.cell(r, col_idx).value
                if isinstance(val, str) and "DocId" in val:
                    return col_letter, r
    return None


def _collect_patches_for_template(path: Path, code: str, name: str) -> list[CellFormulaPatch]:
    """Derive 100% verified, deterministic patches for one 2024 template."""
    import openpyxl

    patches: list[CellFormulaPatch] = []
    seen: set[tuple[str, str]] = set()

    def add(sheet: str, cell: str, action: str, kind: str, before: str, after: str | None = None) -> None:
        key = (sheet, cell.upper())
        if key in seen:
            return
        seen.add(key)
        patches.append(CellFormulaPatch(sheet, cell.upper(), action, kind, before, after))

    # Read exact formula strings from XML (matches surgical engine expectations).
    xml_formulas: dict[str, dict[str, str]] = {}
    with zipfile.ZipFile(path, "r") as zf:
        wb_part = _workbook_part(zf)
        for sname, part in _worksheet_parts(zf, wb_part):
            xml_formulas[sname] = {
                coord.upper(): text
                for coord, text in _formula_nodes(zf.read(part))
                if coord and text
            }

    wb = openpyxl.load_workbook(path, data_only=False, read_only=False)
    try:
        # 1) D38 confirmation index broken #REF! (19 templates)
        d38_sheet = "函证程序实施过程控制检查表"
        if d38_sheet in xml_formulas and xml_formulas[d38_sheet].get("D38") == "目录!#REF!":
            hit = _find_toc_row(wb, ("发函情况表", "发函清单"))
            if hit is not None:
                col_letter, row_num = hit
                add(d38_sheet, "D38", "replace_formula", "broken_ref_d38",
                    "目录!#REF!", f"目录!${col_letter}${row_num}")

        # 2) C28 merged-slave ghost formula (=C5+#REF!-#REF!) across 7 templates
        for sname, fmap in xml_formulas.items():
            f_c28 = fmap.get("C28")
            if f_c28 and f_c28.replace(" ", "").upper() == "C5+#REF!-#REF!":
                ws = wb[sname]
                merged_ranges = {str(r) for r in ws.merged_cells.ranges}
                if "A28:C28" in merged_ranges and "D28" in fmap and "#REF!" not in fmap["D28"].upper():
                    add(sname, "C28", "remove_formula", "ghost_formula_c28", f_c28)

        # 3) EB / KI custody confirmation index broken #REF! (F32/F33)
        if code in ("EB", "KI") and "可供参考程序表" in xml_formulas:
            fmap = xml_formulas["可供参考程序表"]
            hit = _find_toc_row(wb, ("函证程序实施过程控制检查表",))
            if hit is not None:
                col_letter, row_num = hit
                for coord in ("F32", "F33"):
                    if fmap.get(coord) == "目录!#REF!":
                        add("可供参考程序表", coord, "replace_formula", "broken_ref_toc",
                            "目录!#REF!", f"目录!${col_letter}${row_num}")

        # 4) JE 持续经营: remove 4 broken INDEX((#REF!),1,1) formulas in H35:H38 (executor input column)
        if code == "JE" and "JE 程序表" in xml_formulas:
            fmap = xml_formulas["JE 程序表"]
            for r in (35, 36, 37, 38):
                coord = f"H{r}"
                cur = fmap.get(coord)
                if cur and "INDEX((#REF!),1,1)" in cur.replace(" ", "").upper():
                    add("JE 程序表", coord, "remove_formula", "broken_ref_je_executor", cur)

        # 5) HI 新/旧: 分析表!J2 (="索引号："&目录!#REF! -> ="索引号："&DocId)
        if code == "HI" and "分析表" in xml_formulas:
            cur = xml_formulas["分析表"].get("J2")
            if cur and "目录!#REF!" in cur:
                add("分析表", "J2", "replace_formula", "broken_ref_toc", cur, cur.replace("目录!#REF!", "DocId"))

        # 6) EM: 代保管证券检查表!M2 (="索引号："&目录!#REF! -> ="索引号："&目录!$D$28)
        if code == "EM" and "代保管证券检查表" in xml_formulas:
            cur = xml_formulas["代保管证券检查表"].get("M2")
            if cur and "目录!#REF!" in cur:
                hit = _find_toc_row(wb, ("库存债权投资盘点",))
                if hit is not None:
                    col_letter, row_num = hit
                    add("代保管证券检查表", "M2", "replace_formula", "broken_ref_toc",
                        cur, cur.replace("目录!#REF!", f"目录!${col_letter}${row_num}"))

        # 7) EC 新: 坏账准备本期转回(核销)金额检查表!D19 (=坏账准备计算表!#REF! -> =坏账准备计算表!A10)
        if code == "EC" and "新准则" in name and "坏账准备本期转回(核销)金额检查表" in xml_formulas:
            cur = xml_formulas["坏账准备本期转回(核销)金额检查表"].get("D19")
            if cur == "坏账准备计算表!#REF!":
                add("坏账准备本期转回(核销)金额检查表", "D19", "replace_formula", "broken_ref_baddebt",
                    cur, "坏账准备计算表!A10")

        # 8) GG 新: 披露1!B15:H15 (#REF! -> $A15)
        if code == "GG" and "新准则" in name and "披露1" in xml_formulas:
            fmap = xml_formulas["披露1"]
            for col in ("B", "C", "D", "E", "F", "G", "H"):
                coord = f"{col}15"
                cur = fmap.get(coord)
                if cur and ",#REF!," in cur:
                    add("披露1", coord, "replace_formula", "broken_ref_disclosure",
                        cur, cur.replace(",#REF!,", ",$A15,"))

        # 9) EI1 旧: 2 inquiry letter index headers (="索引号："&目录!#REF! -> ="索引号："&DocId)
        if code == "EI1" and "旧准则" in name:
            for sname, coord in (("公共仓库储存存货询证函（示例）", "G2"), ("委托代管存货参考询证函", "F2")):
                cur = xml_formulas.get(sname, {}).get(coord)
                if cur and "目录!#REF!" in cur:
                    add(sname, coord, "replace_formula", "broken_ref_toc", cur, cur.replace("目录!#REF!", "DocId"))

        # 10) HA 新/旧: 委托贷款收益检查表!L2, 可供参考程序表!E68, HA旧!E30
        if code == "HA":
            cur_l2 = xml_formulas.get("委托贷款收益检查表", {}).get("L2")
            if cur_l2 and "目录!#REF!" in cur_l2:
                add("委托贷款收益检查表", "L2", "replace_formula", "broken_ref_toc",
                    cur_l2, cur_l2.replace("目录!#REF!", "DocId"))
            cur_e68 = xml_formulas.get("可供参考程序表", {}).get("E68")
            if cur_e68 == "目录!#REF!":
                add("可供参考程序表", "E68", "remove_formula", "broken_ref_toc", cur_e68)
            cur_e30 = xml_formulas.get("可供参考程序表", {}).get("E30")
            if cur_e30 and "目录!$D$20" in cur_e30 and "目录!#REF!" in cur_e30:
                add("可供参考程序表", "E30", "replace_formula", "broken_ref_toc", cur_e30, "目录!$D$20")

        # 11) VLOOKUP column-index out-of-range (HK expand B:C; FF & HO col_index 2 -> 1)
        if code == "HK" and "审定表" in xml_formulas:
            for coord, cur in xml_formulas["审定表"].items():
                if "VLOOKUP(" in cur.upper() and "$B$37:$B$48,2," in cur.upper():
                    add("审定表", coord, "replace_formula", "vlookup_col",
                        cur, cur.replace("$B$37:$B$48,2,", "$B$37:$C$48,2,"))
        if code == "FF" and "应付职工薪酬审定表" in xml_formulas:
            for coord, cur in xml_formulas["应付职工薪酬审定表"].items():
                if "VLOOKUP(" in cur.upper() and "$B$68:$B$84,2," in cur.upper():
                    fixed_vl = cur.replace("$B$68:$B$84,2,", "$B$68:$B$84,1,")
                    if not fixed_vl.upper().startswith("IFERROR("):
                        fixed_vl = f'IFERROR({fixed_vl},"")'
                    add("应付职工薪酬审定表", coord, "replace_formula", "vlookup_col", cur, fixed_vl)
        if code == "HO" and "审定表" in xml_formulas:
            for coord, cur in xml_formulas["审定表"].items():
                if "VLOOKUP(" in cur.upper() and "$B$37:$B$45,2," in cur.upper():
                    add("审定表", coord, "replace_formula", "vlookup_col",
                        cur, cur.replace("$B$37:$B$45,2,", "$B$37:$B$45,1,"))

        # 12) Verified true truncated SUM ranges (including shared-formula masters)
        if code == "HQ" and "审定表" in xml_formulas:
            cur = xml_formulas["审定表"].get("N12")
            if cur == "ROUND(SUM(N6:N10),2)":
                add("审定表", "N12", "replace_formula", "sum_range", cur, "ROUND(SUM(N6:N11),2)")
        if code == "KK" and "明细表" in xml_formulas:
            for col in ("F", "V"):
                coord = f"{col}15"
                cur = xml_formulas["明细表"].get(coord)
                if cur == f"SUM({col}16:{col}16)":
                    add("明细表", coord, "replace_formula", "sum_range", cur, f"SUM({col}16:{col}17)")
        if code == "FG" and "土地增值税复核" in xml_formulas:
            for col in ("C", "D", "G"):
                coord = f"{col}9"
                cur = xml_formulas["土地增值税复核"].get(coord)
                if cur == f"ROUND(SUM({col}10:{col}11),2)":
                    add("土地增值税复核", coord, "replace_formula", "sum_range", cur, f"ROUND(SUM({col}10:{col}16),2)")
        if code == "KF" and "调整分录汇总" in xml_formulas:
            for c1, c2, coord in (("F", "G", "F37"), ("H", "I", "H37")):
                cur = xml_formulas["调整分录汇总"].get(coord)
                if cur == f"ROUND(SUM({c1}35:{c1}35)-SUM({c2}35:{c2}35),2)":
                    add("调整分录汇总", coord, "replace_formula", "sum_range",
                        cur, f"ROUND(SUM({c1}35:{c1}36)-SUM({c2}35:{c2}36),2)")
        # Wave 3: EB new 披露2!B9:D9 missing R14 (其他 = 指定为FVTPL明细表!G22:I22)
        if code == "EB" and "新准则" in name and "披露2" in xml_formulas:
            for col in ("B", "C", "D"):
                coord = f"{col}9"
                cur = xml_formulas["披露2"].get(coord)
                if cur == f"ROUND(SUM({col}10:{col}13),2)":
                    add("披露2", coord, "replace_formula", "sum_range",
                        cur, f"ROUND(SUM({col}10:{col}14),2)")
        # Wave 3: KE 合同资产 调整分录汇总!F36, H36 missing R35
        if code == "KE" and "调整分录汇总" in xml_formulas:
            for c1, c2, coord in (("F", "G", "F36"), ("H", "I", "H36")):
                cur = xml_formulas["调整分录汇总"].get(coord)
                if cur == f"ROUND(SUM({c1}34:{c1}34)-SUM({c2}34:{c2}34),2)":
                    add("调整分录汇总", coord, "replace_formula", "sum_range",
                        cur, f"ROUND(SUM({c1}34:{c1}35)-SUM({c2}34:{c2}35),2)")
        # Wave 3: ED new/old & EH new/old 账龄分析表（1） missing 4-5yr (R34) & >5yr (R35)
        if code in ("ED", "EH"):
            for sh_age in ("应收账款账龄分析表（1）", "其他应收账龄分析表（1）"):
                fmap_age = xml_formulas.get(sh_age)
                if fmap_age:
                    for col in ("E", "G"):
                        coord = f"{col}36"
                        cur = fmap_age.get(coord)
                        if cur == f"SUM({col}30:{col}33)":
                            add(sh_age, coord, "replace_formula", "sum_range",
                                cur, f"SUM({col}30:{col}35)")

        # Wave 3: FM 长期借款明细及利息复核表!R18 subtracted text header P17 ("合计") instead of O17 (帐面利息)
        if code == "FM" and "长期借款明细及利息复核表" in xml_formulas:
            cur = xml_formulas["长期借款明细及利息复核表"].get("R18")
            if cur == "ROUND(R17-P17,2)":
                add("长期借款明细及利息复核表", "R18", "replace_formula", "formula_col_offset",
                    cur, "ROUND(R17-O17,2)")

        # 13) EN 旧: broken sheet-name typo in 发函情况表!A10:A12 & blank-date YEAR() guards
        if code == "EN" and "旧准则" in name:
            fmap_fh = xml_formulas.get("发函情况表", {})
            for r, typo in ((10, "被函证单位信息核对记录0"), (11, "被函证单位信息核对记录1"), (12, "被函证单位信息核对记录2")):
                cur = fmap_fh.get(f"A{r}")
                if cur == typo:
                    add("发函情况表", f"A{r}", "replace_formula", "broken_name_typo",
                        cur, f"被函证单位信息核对记录!A{r}")
        # Wave 3: Unified blank-date YEAR() guards across EN/ED/EH/KE credit-loss estimate sheets
        blank_year_sheets = {
            "EN. 长期应收款（旧准则）.xlsx": ("坏账准备会计估计检查（旧准则适用）",),
            "EN 长期应收款（新准则）.xlsx": ("预期信用损失会计估计检查",),
            "ED 应收账款（新准则）.xlsx": ("预期信用损失会计估计检查（新准则适用）",),
            "ED 应收账款（旧准则).xlsx": ("坏账准备会计估计检查（旧准则适用）",),
            "EH 其他应收款（新准则）.xlsx": ("预期信用损失会计估计检查",),
            "EH 其他应收款（旧准则）.xlsx": ("坏账准备会计估计检查",),
            "KE 合同资产（新准则）.xlsx": ("预期信用损失会计估计检查（新准则适用）",),
        }
        for sh_yr in blank_year_sheets.get(name, ()):
            for coord, cur in xml_formulas.get(sh_yr, {}).items():
                u = cur.upper()
                if "YEAR(" in u and not u.startswith("IFERROR(") and "#REF!" not in u and "_XLL." not in u:
                    add(sh_yr, coord, "replace_formula", "blank_date_guard",
                        cur, f'IFERROR({cur},"")')

        # 14) EW 无形资产: B4 + L6..L20 blank-date guard eliminates all 55 cascading #VALUE! errors
        if code == "EW" and "无形资产摊销（不含减值准备）" in xml_formulas:
            fmap_ew = xml_formulas["无形资产摊销（不含减值准备）"]
            cur = fmap_ew.get("B4")
            if cur == "DATE(YEAR(D4),1,1)":
                add("无形资产摊销（不含减值准备）", "B4", "replace_formula", "blank_date_guard",
                    cur, "IF(ISNUMBER(D4),DATE(YEAR(D4),1,1),0)")
            for coord, ftxt in fmap_ew.items():
                if coord.startswith("L") and "YEAR($D$4)" in ftxt and not ftxt.upper().startswith("IFERROR("):
                    add("无形资产摊销（不含减值准备）", coord, "replace_formula", "blank_date_guard",
                        ftxt, f"IFERROR({ftxt},0)")

        # 15) Verified raw-division ratio formulas -> IFERROR(expr,0) zero-denominator guard
        # (100% mathematically identical for non-zero denominators; prevents blank/zero #DIV/0!)
        div0_sheet_map = {
            "EI2 原材料.xlsx": ("原材料采购细节测试-从合同到凭证", "原材料采购细节测试-从凭证到合同", "从关联方采购的尚未使用（或出售）的原材料"),
            "EI4 库存商品.xlsx": ("外购库存商品细节测试-从合同到凭证", "外购库存商品细节测试-从凭证到合同", "从关联方采购的尚未使用（或出售）的库存商品"),
            "EI5 周转材料.xlsx": ("周转材料分析比较表", "从关联方采购的尚未使用（或出售）的周转材料"),
            "EL 可供出售金融资产（旧准则）.xlsx": ("可供出售金融资产减值分析及测试2",),
            "FT 递延收益（旧准则）.xlsx": ("递延收益－奖励积分审核记录",),
            "FY 租赁负债.xlsx": ("审计备忘录",),
            "GA 实收资本.xlsx": ("审定表 (非上市适用)", "审定表 (外币适用)"),
            "HQ 净敞口套期损益（新准则）.xlsx": ("审定表",),
            "KF 合同取得成本.xlsx": ("摊销测算",),
            "FD 应付账款.xlsx": ("应付账款替代测试",),
            "FJ 其他应付款.xlsx": ("其他应付款账龄分析表",),
            # Wave 3 verified blank-denominator #DIV/0! sheets
            "EE 预付款项.xlsx": ("预付款项明细表", "预付款项账龄分析表"),
            "EI3 生产成本.xlsx": ("制造费用月度发生额明细表及分析",),
            "EQ 固定资产.xlsx": ("比例分析表",),
            "KJ 使用权资产（新准则）.xlsx": ("可收回金额测试表",),
            "GG 其他综合收益（新准则）.xlsx": ("其他综合收益审定表",),
            "ED 应收账款（新准则）.xlsx": (
                "余额及交易额前10名重点测试汇总表",
                "应收账款函证替代（或重点）测试（2）",
                "应收账款指标分析表",
                "应收账款明细表",
                "应收账款账龄分析表（1）",
                "期后交易检查",
            ),
            "ED 应收账款（旧准则).xlsx": (
                "余额及交易额前10名重点测试汇总表",
                "应收账款函证替代（或重点）测试（2）",
                "应收账款指标分析表",
                "应收账款明细表",
                "应收账款账龄分析表（1）",
                "期后交易检查",
            ),
            "EH 其他应收款（新准则）.xlsx": ("其他应收账龄分析表（1）", "期后交易检查"),
            "EH 其他应收款（旧准则）.xlsx": ("其他应收账龄分析表（1）", "期后交易检查"),
            "KE 合同资产（新准则）.xlsx": ("余额及交易额前10名重点测试汇总表", "合同资产指标分析表", "合同资产账龄分析表"),
            "EI1 存货审定、跌价准备、监盘（旧准则）.xlsx": (
                "仓储情况检查",
                "存货库龄分析表",
                "存货总体分析表",
                "存货明细账与监盘报告核对表",
                "存货监（抽）盘倒轧核对表",
            ),
            "EI1 存货审定、跌价准备、监盘（新准则)（2024年修订）.xlsx": (
                "仓储情况检查",
                "存货库龄分析表",
                "存货总体分析表",
                "存货明细账与监盘报告核对表",
                "存货监（抽）盘倒轧核对表",
                "披露12",
                "披露13",
            ),
            "HA 营业收入-一般企业（新准则）（2024修订）.xlsx": (
                "主营业务按产品分类的趋势及结构分析",
                "主营业务收入截止测试(从发货单到明细账)",
                "主营业务收入截止测试(从明细账到发货单)",
                "主营业务收入细节测试（从合同到明细账）",
                "主营业务收入细节测试（从明细账到合同）",
                "其他业务收入细节测试（从明细账到合同）",
                "主要产品毛利率同业比较表",
                "实地走访客户记录",
                "楼盘销售价格分析表",
                "经销商(加盟商)分析表",
                "营业收入函证替代（或重点）测试（2）",
                "销售退回发生额查验记录",
            ),
            "HA 营业收入-一般企业（旧准则）.xlsx": (
                "主营业务按产品分类的趋势及结构分析",
                "主营业务收入截止测试(从发货单到明细账)",
                "主营业务收入截止测试(从明细账到发货单)",
                "主营业务收入细节测试（从合同到明细账）",
                "主营业务收入细节测试（从明细账到合同）",
                "其他业务收入细节测试（从明细账到合同）",
                "主要产品毛利率同业比较表",
                "实地走访客户记录",
                "楼盘销售价格分析表",
                "经销商(加盟商)分析表",
                "营业收入函证替代（或重点）测试（2）",
                "销售退回发生额查验记录",
            ),
        }
        # Wave 4: EH old 披露1!E4:E5, I4:I5 guarded numerator (D/H=0) instead of denominator (B/F=0)
        if code == "EH" and "旧准则" in name and "披露1" in xml_formulas:
            fmap_d1 = xml_formulas["披露1"]
            for coord in ("E4", "E5", "I4", "I5"):
                cur = fmap_d1.get(coord)
                if cur and cur.upper().startswith("IF(") and "/" in cur and "IFERROR(" not in cur.upper():
                    add("披露1", coord, "replace_formula", "div0_guard", cur, f"IFERROR({cur},0)")

        # Wave 4B: Across all templates, guard IF(num=0, <val>, <expr/denom>) where denom != num
        # and there is no nested IF(denom=0, ...) guard (100% mathematically identical for denom!=0).
        num_guard_re = re.compile(r"(?i)^IF\(\s*(\$?[A-Z]{1,3}\$?\d+)\s*=\s*0\s*,([^()]+|\([^()]*\)),(.*?)\)$")
        div_denom_re = re.compile(r"/\s*(\$?[A-Z]{1,3}\$?\d+)\b")
        skip_num_tokens = ("#REF!", "#NAME?", "_XLL.", "IFERROR(", "VLOOKUP(", "HLOOKUP(", "MATCH(")
        for sname, fmap in xml_formulas.items():
            for coord, cur in fmap.items():
                if not cur or "/" not in cur:
                    continue
                u = cur.upper()
                if any(tok in u for tok in skip_num_tokens):
                    continue
                m_ng = num_guard_re.match(cur.strip())
                if not m_ng:
                    continue
                guarded_ref = m_ng.group(1).replace("$", "").upper()
                rest_expr = m_ng.group(3)
                if re.search(r"(?i)\bIF\s*\(", rest_expr):
                    continue
                if any(dm.group(1).replace("$", "").upper() != guarded_ref for dm in div_denom_re.finditer(rest_expr)):
                    add(sname, coord, "replace_formula", "div0_guard", cur, f"IFERROR({cur},0)")

        skip_div_tokens = ("#REF!", "#NAME?", "_XLL.", "VLOOKUP(", "HLOOKUP(", "MATCH(")
        for sname in div0_sheet_map.get(name, ()):
            for coord, cur in xml_formulas.get(sname, {}).items():
                u = cur.upper()
                is_div_or_avg = ("/" in cur) or ("AVERAGE(" in u)
                if (
                    is_div_or_avg
                    and not u.startswith(("IF(", "IFERROR("))
                    and not any(tok in u for tok in skip_div_tokens)
                ):
                    add(sname, coord, "replace_formula", "div0_guard", cur, f"IFERROR({cur},0)")
    finally:
        wb.close()

    return patches


def main() -> int:
    parser = argparse.ArgumentParser(description="Build surgically repaired 2024 template copies.")
    parser.add_argument("--template-dir", required=True, help="Read-only original 2024 template library directory.")
    parser.add_argument("--out-dir", required=True, help="Output directory for repaired template copies.")
    parser.add_argument("--report-out", help="Optional JSON report path (redacted, no local absolute paths).")
    args = parser.parse_args()

    tpl_root = Path(args.template_dir).expanduser().resolve()
    out_root = Path(args.out_dir).expanduser().resolve()
    if tpl_root == out_root or out_root.is_relative_to(tpl_root):
        raise SystemExit("out-dir must be outside template-dir.")

    catalog = subjects.catalog()
    repaired_records: list[dict[str, Any]] = []
    untouched = 0
    errors: list[dict[str, Any]] = []

    for src in sorted(tpl_root.rglob("*.xlsx")):
        orig_sha = hashlib.sha256(src.read_bytes()).hexdigest()
        layout = catalog.get(orig_sha)
        if layout is None:
            continue
        code, name = layout["code"], layout["name"]
        rel = src.relative_to(tpl_root)
        dst = out_root / rel
        try:
            explicit_patches = _collect_patches_for_template(src, code, name)
            res = repair_template_copy(
                template=src,
                out=dst,
                patches=explicit_patches,
                include_curly_quotes=True,
                overwrite=True,
            )
            if res["changed"]:
                repaired_records.append({
                    "code": code,
                    "name": name,
                    "relativePath": rel.as_posix(),
                    "originalSha256": res["originalSha256"],
                    "originalTemplateId": res["originalSha256"][:12],
                    "repairedSha256": res["repairedSha256"],
                    "repairKinds": res["repairKinds"],
                    "patchCount": res["patchCount"],
                    "repairedFormulaLocations": res["repairedFormulaLocations"],
                    "removedFormulaLocations": res["removedFormulaLocations"],
                })
            else:
                untouched += 1
        except Exception as exc:
            errors.append({"code": code, "name": name, "error": f"{type(exc).__name__}: {exc}"})

    summary = {
        "repairedCount": len(repaired_records),
        "untouchedCount": untouched,
        "errorCount": len(errors),
        "errors": errors,
        "records": repaired_records,
    }
    if args.report_out:
        Path(args.report_out).write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    by_kind: dict[str, int] = {}
    for rec in repaired_records:
        for k in rec["repairKinds"]:
            by_kind[k] = by_kind.get(k, 0) + 1
    print(json.dumps({
        "repairedCount": len(repaired_records),
        "untouchedCount": untouched,
        "errorCount": len(errors),
        "templatesByRepairKind": dict(sorted(by_kind.items())),
        "errors": errors,
    }, ensure_ascii=False, indent=2))
    return 1 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
