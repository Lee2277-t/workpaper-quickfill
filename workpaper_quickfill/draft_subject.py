"""Prepare ledger profiles from explicit mappings without changing workbooks."""

import json
import re
from pathlib import Path

from . import subjects
from .batch_source import BatchLedgers
from .errors import _FillError
from .subjects import require


def _targets(mappings):
    targets = {}
    for spec in mappings:
        match = re.fullmatch(r"(.+)!([1-9][0-9]{0,6})=([^=]+)", spec)
        require(match, "--balance 应为 目标工作表!行号=科目编码。")
        sheet, row, code = match.groups()
        code = code.strip()
        require(code and not code.startswith("#") and code not in targets,
                "科目编码为空、错误值或重复使用。")
        targets[code] = (sheet, int(row))
    return targets


def _journal_entries(mappings):
    entries = []
    for spec in mappings:
        match = re.fullmatch(r"(.+)!([1-9][0-9]{0,6})=([借贷]):([^=:]+)", spec)
        require(match, "--journal 应为 目标工作表!行号=借或贷:编码[,编码]。")
        sheet, row, direction, raw = match.groups()
        codes = [part.strip() for part in raw.split(",")]
        require(all(c and c != "None" and not c.startswith("#") for c in codes),
                "序时账编码为空或含错误值。")
        entries.append({"sheet": sheet, "row": int(row),
                        "journal": {"direction": direction, "codes": codes}})
    return entries


def _source(book, read_rows, sheet, targets):
    require(sheet is None or sheet in book.sheetnames, "指定的来源工作表不存在。")
    journal = targets is None
    # The plan checks every journal header and row. Avoid scanning a known sheet twice.
    if journal and (sheet is not None or len(book.worksheets) == 1):
        return sheet or book.worksheets[0].title, {}
    label, width = ("序时账", 13) if journal else ("余额表", 10)
    header = subjects.is_journal_header if journal else subjects.is_balance_header
    selected = None
    found = {}
    for ws in book.worksheets:
        if sheet is not None and ws.title != sheet:
            continue
        rows = read_rows(ws, width) if read_rows else ws.iter_rows(max_col=width, values_only=True)
        for index, row in enumerate(rows, 1):
            if header(row):
                require(selected is None, f"{label}不唯一或表头重复，请核对后用 --source-sheet 指定。")
                selected = ws.title
                continue
            if journal or selected != ws.title or row[0] is None:
                continue
            code = subjects.code_text(row[0])
            if code not in targets:
                continue
            require(code not in found, "余额表编码重复，请核实辅助核算并手工配置。")
            name = row[1]
            require(isinstance(name, str) and name.strip() and not name.lstrip().startswith(("=", "#")),
                    f"余额表第 {index} 行科目名称缺失、为公式或错误值。")
            found[code] = (name, index)
    require(selected is not None, f"找不到{label}表头。")
    if journal:
        return selected, found
    missing = [str(i) for i, code in enumerate(targets, 1) if code not in found]
    require(not missing, "余额表找不到以下 --balance 参数的编码（按顺序编号）：" + "、".join(missing))
    return selected, found


def draft_profile(template, data, *, balance=None, journal=None, source_sheet=None,
                  period_end=None, ledgers=None):
    from openpyxl import load_workbook

    require((balance is None) != (journal is None), "请在 --balance 和 --journal 中选择一种账簿。")
    mappings = journal if journal is not None else balance
    require(isinstance(mappings, list) and mappings and all(isinstance(s, str) for s in mappings),
            "映射必须是非空字符串数组。")
    require(data.is_file() and data.suffix.lower() in (".xlsx", ".xlsm"), "请提供 xlsx 或 xlsm 账簿。")
    template_id, layout = subjects.identify(template)
    toc = {}
    if period_end is not None:
        require(isinstance(period_end, str), "periodEnd 必须是日期字符串。")
        subjects._parse_period_end(period_end)
        toc["periodEnd"] = period_end.strip()
    if journal is not None:
        require(toc, "序时账必须提供截止日 --period-end。")
        entries = _journal_entries(journal)
        targets = None
    else:
        targets = _targets(balance)
    # Discovery and plan validation share rows, but never a previous validation result.
    if ledgers is None:
        ledgers = BatchLedgers([data, data])
    source, read_rows = ledgers.source(data)
    book = load_workbook(source, read_only=True, data_only=False, keep_links=False)
    try:
        sheet, found = _source(book, read_rows, source_sheet, targets)
    finally:
        book.close()

    if targets is not None:
        entries = [
            {"sheet": tab, "row": row, "balance": {"code": code, "name": found[code][0]}}
            for code, (tab, row) in targets.items()
        ]
    profile = {"kind": "subject", "templateId": template_id, "subject": layout["code"],
               "source": {"sheet": sheet}, "entries": entries}
    if toc:
        profile["toc"] = toc
    plan = subjects.build_plan(template, data, profile, toc, ledgers=ledgers)
    warnings = list(plan.get("warnings", []))
    for entry in entries:
        tab, row = entry["sheet"], entry["row"]
        label = layout["tables"][tab].get("labels", {}).get(str(row))
        if label and "balance" in entry and label != entry["balance"]["name"]:
            warnings.append(f"{tab}!{row} 登记标签为「{label}」，与来源科目名称不完全一致。")
    warnings.append("请复核科目与目标行的业务对应关系。草稿未签认，未执行写入和填后审核。")
    result = {"profile": profile, "plannedCells": plan["cellCount"], "warnings": warnings}
    if journal is not None:
        warnings.append("序时账仅含月日，请核对账簿年度、币种、单位和列报方向。")
        result["journalStats"] = plan["current"]
    else:
        result["sourceRows"] = [found[code][1] for code in targets]
    return result


def write_profile(dest, profile):
    require(dest.suffix.lower() == ".json", "配置草稿只支持另存为 .json 文件。")
    with dest.open("x", encoding="utf-8") as stream:
        json.dump(profile, stream, ensure_ascii=False, indent=2)
        stream.write("\n")


def draft_from_args(args):
    try:
        draft = draft_profile(Path(args.template).expanduser(), Path(args.data).expanduser(),
                              balance=args.balance, journal=args.journal,
                              source_sheet=args.source_sheet, period_end=args.period_end)
        if args.profile_out is not None:
            write_profile(Path(args.profile_out).expanduser(), draft["profile"])
        return {"command": "draft-subject", "passed": True, "exitCode": 0, **draft}
    except _FillError as exc:
        message = exc.message
    except FileExistsError:
        message = "配置文件已存在，未覆盖。"
    except OSError:
        message = "无法读取工作簿或创建配置，请核对路径和文件权限。"
    except Exception as exc:
        message = f"生成草稿失败（{type(exc).__name__}），请检查输入文件。"
    return {"command": "draft-subject", "passed": False, "exitCode": 2,
            "failures": [{"type": "draft_subject_invalid", "message": message}]}
