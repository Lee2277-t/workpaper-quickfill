"""Synthetic HD/HE workpaper fixtures used only by the test-suite.

No client data, names, account numbers or amounts are stored here.  The
structure mirrors the HE management-expense template enough for expense-core.js
to identify it and for excel_batch/audit_verify to exercise the real pipeline.
"""

from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook


def _make_he_template(path: Path, *, with_existing_error: bool = False) -> None:
    wb = Workbook()
    toc = wb.active
    toc.title = "目录"
    for row in [
        ["目录"],
        ["被审计单位：", None, None, "索引号：", None, "HE"],
        ["项目：", None, "管理费用", "财务报表截止日/期间：", None, None],
        ["编制人：", None, None, "复核人：", None, None],
        ["日期：", None, None, "日期：", None, None],
    ]:
        toc.append(row)

    audit = wb.create_sheet("管理费用审定表")
    for row in [
        [None, "管理费用审定表"],
        [],
        [],
        [None, "项目名称", "本期发生额", None, None, None, None, "上期发生额"],
        [None, None, "本期未审数", "审计调整", "重分类调整", "本期审定数", "结构比", "上期审定数"],
        [None, "业务招待费"],
        [None, "办公费"],
        [None, "……"],
        [None, "其他"],
        [None, "合计"],
    ]:
        audit.append(row)
    for row in (6, 7, 8, 9):
        audit[f"F{row}"] = f"=SUM(C{row}:E{row})"
    audit["C10"] = "=ROUND(SUM(C6:C9),2)"

    monthly = wb.create_sheet("管理费用月明细表")
    for row in [
        [None, "管理费用月明细表"],
        [],
        [],
        [],
        [
            None,
            "项目名称",
            "1月",
            "2月",
            "3月",
            "4月",
            "5月",
            "6月",
            "7月",
            "8月",
            "9月",
            "10月",
            "11月",
            "12月",
            "本期合计",
        ],
        [None, None],
        [None, None],
        [None, None],
        [None, None],
        [None, "合计"],
        [None, "各月比例"],
        [None, "上年未审及审定数"],
    ]:
        monthly.append(row)
    for row, label in [(6, "业务招待费"), (7, "办公费"), (8, "……"), (9, "其他")]:
        monthly[f"B{row}"] = label
    monthly["O7"] = "=ROUND(SUM(C7:N7),2)"
    if with_existing_error:
        detail = wb.create_sheet("细节性测试样本量确定及结果评估底稿")
        detail["E30"] = "=NOSUCHFUNCTION(1)"
    wb.save(path)


JOURNAL_HEADERS = [
    "月",
    "日",
    "凭证号",
    "分录号",
    "摘要",
    "科目编码",
    "科目名称",
    "辅助项",
    "币种",
    "原币",
    "本币",
    "原币",
    "本币",
    "来源模块",
]


def _make_journal(path: Path, rows: list[list[object]]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "新的工作表"
    ws.append(JOURNAL_HEADERS)
    for row in rows:
        ws.append(row)
    wb.save(path)


def build_he_fixture(
    root: Path,
    *,
    clean: bool = False,
    with_existing_error: bool = False,
    with_low_confidence: bool = False,
) -> dict[str, Path]:
    """Write the synthetic HE template, journals and an expense profile.

    ``clean`` uses only an office-expense row mapped to an existing monthly
    project.  That fixture passes the plan self-checks and is used for the
    strict end-to-end fill.  The default fixture also includes legal fees that
    exercise a placeholder rename and a missing static monthly label.
    """

    template = root / "he-template.xlsx"
    current = root / "cur.xlsx"
    prior = root / "prior.xlsx"
    profile = root / "expense-profile.json"
    _make_he_template(template, with_existing_error=with_existing_error)
    rows = [
        ["05", "10", "记-1", 1, "办公费", "660206", "管理费用\\办公费\\其他", "", "人民币", 100, 100, None, None, "总账"],
    ]
    if not clean:
        rows.extend(
            [
                ["06", "10", "记-2", 1, "法务费", "660299", "管理费用\\法律服务费\\法务费", "", "人民币", 25000, 25000, None, None, "总账"],
                ["03", "21", "记-3", 1, "结息", "660302", "财务费用\\利息收入", "", "人民币", -10.5, -10.5, None, None, "总账"],
            ]
        )
    if with_low_confidence:
        rows.append(
            ["07", "15", "记-4", 1, "外部培训", "660204", "管理费用\\培训费\\外部培训", "", "人民币", 3000, 3000, None, None, "总账"]
        )
    _make_journal(current, rows)
    _make_journal(
        prior,
        [
            ["06", "12", "记-1", 1, "上年法务费", "660299", "管理费用\\法律服务费\\法务费", "", "人民币", 15000, 15000, None, None, "总账"],
        ],
    )
    profile_obj = {
        "kind": "expense",
        "subject": "6602",
        "toc": {
            "company": "示例科技有限公司",
            "periodEnd": "2026/12/31",
            "preparer": "测试员",
        },
        "verify": {"allowPlaceholders": True},
    }
    if with_existing_error:
        profile_obj["verify"]["acceptedExistingErrors"] = [
            {
                "location": "细节性测试样本量确定及结果评估底稿!E30",
                "errorValue": "#NAME?",
            }
        ]
    if not clean:
        profile_obj["source"] = {"prior": "prior.xlsx"}
        profile_obj["overrides"] = {"6602|法律服务费|": "法律费用"}
    profile.write_text(
        json.dumps(profile_obj, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return {
        "template": template,
        "current": current,
        "prior": prior,
        "profile": profile,
    }


def build_hd_fixture(root: Path) -> dict[str, Path]:
    template = root / "hd.xlsx"
    wb = Workbook()
    toc = wb.active
    toc.title = "目录"
    toc["C3"] = "销售费用"
    audit = wb.create_sheet("审定表")
    audit["B1"] = "销售费用审定表"
    audit["B5"], audit["C5"], audit["I5"] = "项目名称", "本期未审数", "上年同期审定额"
    audit["F6"] = "金额"
    audit["B7"], audit["B8"], audit["B31"] = "包装费", "运输装卸费", "合计"
    audit["C31"], audit["I31"] = "=SUM(C7:C30)", "=SUM(I7:I30)"
    monthly = wb.create_sheet("月度明细表")
    monthly["B4"], monthly["B5"], monthly["B6"] = "项目名称", "包装费", "……"
    for month in range(1, 13):
        monthly.cell(4, month + 2, f"{month}月")
    monthly["B15"], monthly["B17"] = "合计", "上年未审及审定数"
    monthly["O5"], monthly["O6"] = "=SUM(C5:N5)", "=SUM(C6:N6)"
    monthly["O15"], monthly["O17"] = "=SUM(O5:O14)", "=SUM(C17:N17)"
    wb.save(template)

    current, prior = root / "cur.xlsx", root / "prior.xlsx"
    _make_journal(current, [
        ["01", "10", "记-1", 1, "包装", "660101", "销售费用\\包装费", "", "人民币", 120, 120],
        ["02", "10", "记-2", 1, "冲回", "660101", "销售费用\\包装费", "", "人民币", None, None, 5, 5],
        ["05", "10", "记-3", 1, "运费", "660102", "销售费用\\运费", "", "人民币", 150, 150],
        ["12", "31", "记-4", 1, "结转损益", "660102", "销售费用\\运费", "", "人民币", None, None, 150, 150],
        ["05", "10", "记-5", 1, "办公", "660206", "管理费用\\办公费", "", "人民币", 100, 100],
    ])
    _make_journal(prior, [
        ["04", "10", "记-1", 1, "运费", "660102", "销售费用\\运费", "", "人民币", 170, 170],
    ])
    profile = root / "hd.json"
    profile.write_text(json.dumps({
        "kind": "expense", "subject": "6601", "source": {"prior": prior.name},
        "toc": {"company": "甲公司", "periodEnd": "2026/12/31"},
    }), encoding="utf-8")
    return {"template": template, "current": current, "prior": prior, "profile": profile}
