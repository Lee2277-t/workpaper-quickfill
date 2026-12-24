"""Draft EQ attachment indexes for explicitly identified, already populated rows."""

import json
from pathlib import Path
import re
import sys

from .draft_subject import write_profile
from .errors import _FillError
from .excel_common import _discover_tools
from .runner import run_process
from .subjects import require


def _inventory(args):
    _, audit = _discover_tools(args.verifier)
    script = audit.with_name("eq_scans.py")
    require(script.is_file(), "请使用含 eq_scans.py 的快速审核目录。")
    cmd = [sys.executable, "-B", str(script), str(Path(args.scans).expanduser())]
    if getattr(args, "extract", False):
        cmd.extend(["--photos", "--extract"])
    result = run_process(cmd, timeout=300)
    require(result.returncode == 0, "无法读取扫描目录或 RAR，请核对文件及 7-Zip。")
    return json.loads(result.stdout)


def _profile(template, mappings, inventory):
    from openpyxl import load_workbook
    from .excel_fill import _ensure_blank_target

    require(template and Path(template).suffix.lower() == ".xlsx",
            "绑定行号时请提供已有明细的 xlsx 模板。")
    blocked = set()
    for issue in inventory["failures"]:
        blocked.update(issue.get("refs", []))
        if "ref" in issue:
            blocked.add(issue["ref"])
        else:
            require(issue.get("refs"), "请先处理无法识别的附件索引。")
    review_buckets = inventory.get("evidenceReview") or {}
    for bucket in ("conflicts", "duplicates", "missingPages"):
        for issue in review_buckets.get(bucket) or []:
            blocked.update(issue.get("refs", []))
            if "ref" in issue:
                blocked.add(issue["ref"])
    fixed, used, targets = [], set(), set()
    existing = {}
    book = load_workbook(Path(template).expanduser(), data_only=False, keep_links=False)
    try:
        for mapping in mappings:
            match = re.fullmatch(r"(EQ[0-9-]+)=([1-9][0-9]{0,6})", mapping)
            require(match, "--bind 应为索引=行号，例如 EQ3-1=6。")
            ref, row = match[1], int(match[2])
            require(ref not in blocked and ref in inventory["items"],
                    "索引缺少附件、文件格式异常或内容重复，请复核。")
            item = inventory["items"][ref]
            sheet, col = item["sheet"], item["column"]
            require(sheet in book.sheetnames, "模板缺少对应工作表。")
            ws = book[sheet]
            require(ws[f"{col}{item['headerRow']}"].value == item["header"],
                    "索引列表头不符。")
            key = "B4" if col in ("O", "M") else "A5"
            label = {"O": "凭证编号", "M": "凭证编号", "Q": "房屋建筑物名称", "L": "车辆品牌/型号规格"}[col]
            require(ws[key].value == label, "明细标识列表头不符。")
            require(6 <= row <= ws.max_row, "目标行超出明细区。")
            if sheet not in existing:
                existing[sheet] = {str(cell.value).strip().upper() for cell in ws[col][5:] if cell.value}
            require(ref not in existing[sheet], "表中已有此索引，请复核原有绑定。")
            identifier = ws[key[0] + str(row)]
            require(identifier.data_type not in ("f", "e") and str(identifier.value or "").strip()
                    and str(identifier.value).strip() not in ("合计", "小计"),
                    "目标行缺少可核实的凭证编号或资产名称。")
            address = f"{col}{row}"
            require(ref not in used and (sheet, address) not in targets, "索引或目标格重复。")
            _ensure_blank_target(ws, row, ord(col) - ord("A") + 1, sheet=sheet)
            used.add(ref)
            targets.add((sheet, address))
            fixed.append({"sheet": sheet, "cell": address, "value": ref, "previous": None})
    finally:
        book.close()
    return {"version": 1, "kind": "cells", "fixed": fixed}


def draft_eq_from_args(args):
    payload = {"command": "draft-eq-evidence", "deliveryVerified": False,
               "review": "仅核对附件索引和格式，需另核正文、归属和目标行。未写入工作簿。"}
    try:
        inventory = _inventory(args)
        payload.update(files=inventory["files"], unindexed=inventory["unindexed"],
                       scope="selected_bindings" if args.bind else "inventory",
                       indexes=list(inventory["items"]), scanIssues=inventory["failures"])
        if "evidenceCandidates" in inventory:
            # Unconfirmed extracted candidates stay read-only and are never auto-written into profile.fixed.
            payload["evidenceCandidates"] = [
                {**cand, "confirmed": False} for cand in inventory["evidenceCandidates"]
            ]
        if "evidenceReview" in inventory:
            payload["evidenceReview"] = inventory["evidenceReview"]
        if inventory.get("photoChecks"):
            payload["photoChecks"] = inventory["photoChecks"]
        if args.bind:
            profile = _profile(args.template, args.bind, inventory)
            if args.profile_out:
                write_profile(Path(args.profile_out).expanduser(), profile)
            payload["profile"] = profile
        else:
            require(not args.profile_out, "请先用 --bind 明确索引与目标行。")
            require(not inventory["failures"], "存在待核对的附件，请查看 scanIssues。")
        return {**payload, "passed": True, "exitCode": 0}
    except _FillError as exc:
        message = exc.message
    except FileExistsError:
        message = "输出配置已存在，未覆盖。"
    except Exception as exc:
        message = f"请检查附件、模板和输出路径（{type(exc).__name__}）。"
    return {**payload, "passed": False, "exitCode": 2,
            "failures": [{"type": "eq_draft_invalid", "message": message}]}
