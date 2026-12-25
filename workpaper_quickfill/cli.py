"""Unified command line entry for Workpaper QuickFill."""

from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path
from typing import Any, Sequence

from . import __version__


def add_common_fill_args(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--template", required=True, help="模板路径（Word .docx / Excel .xlsx）")
    parser.add_argument("--data", required=True, help="源数据 Excel（Word 为清单，Excel 为待填数据）")
    parser.add_argument("--out", required=True, help="输出位置（Word 为目录，Excel 为工作簿文件）")
    parser.add_argument(
        "--profile",
        help="模板规则/映射 JSON（Word 传给 word-batch-generator；Excel 为本工具的 cells/expense/subject 填充规则）",
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="workpaper-quickfill",
        description="以 Excel 为数据源快速填写 Word/Excel 模板，并在填写后自动审核。",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    subparsers = parser.add_subparsers(dest="subcommand", required=True)

    fill = subparsers.add_parser(
        "fill",
        help="按模板类型自动分流：.docx 填清单，.xlsx 按 cells/expense/subject profile 填底稿；填后自动审核",
    )
    add_common_fill_args(fill)

    # Verification options shared with the final gate.
    fill.add_argument("--stale-year", action="append", help="待拦截旧年份，可重复或写成 2024,2025")
    fill.add_argument("--forbid-text", action="append", help="Word 填后必须消失的模板示例文字，可重复")
    fill.add_argument("--allow-unchanged", action="store_true", help="Word 填后不比较正文是否与模板完全相同")
    fill.add_argument("--expected-count", type=int, help="Word 正文份数，预检时必须与清单分组数相同")
    fill.add_argument("--dry-run", action="store_true", help="只做预检/映射检查，不写任何输出文件")
    fill.add_argument("--no-verify", action="store_true", help="只填写，不执行填后审核（不建议）")
    fill.add_argument("--overwrite", action="store_true", help="允许覆盖目标位置已有的输出文件")
    fill.add_argument(
        "--compact",
        action="store_true",
        help="只输出紧凑 JSON：压缩空白并去掉 assessment.steps 明细；排障时去掉该参数可看全量",
    )

    # Word backend options (only used when template is .docx).
    word = fill.add_argument_group("Word 分支")
    word.add_argument("--word-engine", help="word-batch-generator 的 cli.py / EXE 路径")
    word.add_argument(
        "--accept-detected",
        action="store_true",
        help="未提供 --profile 时，显式接受自动识别的有效规则（仍会先跑 inspect 门禁）",
    )
    word.add_argument("--sheet", help="清单工作表名称")
    word.add_argument("--header-row", type=int, help="清单表头行号")
    word.add_argument(
        "--mode",
        choices=["auto", "highlight", "sample", "placeholder", "manual"],
        help="Word 自动识别模式",
    )
    word.add_argument("--sample-row", type=int, help="无高亮样本反推的基准行")
    word.add_argument("--rule", action="append", help="手动替换规则（Word 引擎格式，可重复）")
    word.add_argument("--filename-pattern", help="输出文件名模板")
    word.add_argument("--group-by", help="按列分文件夹")
    word.add_argument("--merge-by", action="append", help="一对多合并列，可重复或逗号分隔")
    word.add_argument("--merge-print", action="store_true", help="额外生成合并打印总档")
    word.add_argument("--export-pdf", action="store_true", help="额外批量导出 PDF（需本机 Word/WPS）")
    word.add_argument("--export-ledger", action="store_true", help="导出发函控制清单")
    word.add_argument(
        "--include-hidden",
        action="store_true",
        help="连 Excel 隐藏行一起生成（默认只处理可见行）",
    )
    word.add_argument("--allow-unmapped", action="store_true", help="允许未启用/未映射字段继续生成")
    word.add_argument(
        "--allow-weak-anchors",
        action="store_true",
        help="允许样本反推使用短/纯数值锚点（不建议）",
    )
    word.add_argument("--save-profile", help="把本次 inspect 得到的有效 Word profile 另存为 JSON")

    # Excel options.
    excel = fill.add_argument_group("Excel 分支")
    excel.add_argument("--tieout", help="勾稽核平规则 JSON（传给 workpaper-verifier）")
    excel.add_argument("--cache-dir", help="模板指纹缓存目录（传给 workpaper-verifier）")
    excel.add_argument("--cutoff", help="基准日 YYYY-MM-DD（Excel 填后审核）")
    excel.add_argument("--allow-placeholders", action="store_true", help="Excel 填后审核允许模板占位符")
    excel.add_argument("--check-hygiene", action="store_true", help="透传给 workpaper-verifier：检查外链、隐藏表、易失性公式、循环引用与硬编码覆盖")
    excel.add_argument("--sarif", help="透传给 workpaper-verifier：导出 SARIF 2.1.0 报告路径")
    excel.add_argument("--recalc", action="store_true", help="Excel 填后审核前用 Excel 重算")
    excel.add_argument(
        "--excel-daemon",
        action="store_true",
        help="按需复用本机串行 Excel COM 守护进程（也可用 WORKPAPER_EXCEL_DAEMON=1 启用；不可用时自动回退一次性调用）",
    )
    excel.add_argument("--verifier", help="workpaper-verifier 仓库或 audit_verify.py 路径")
    excel.add_argument("--prior-data", help="上期序时账（expense 损益科目配方）")
    excel.add_argument(
        "--set",
        dest="toc_set",
        action="append",
        metavar="KEY=VALUE",
        help="expense 目录字段，可重复：company/periodEnd/preparer/reviewer/preparedDate/reviewedDate",
    )
    excel.add_argument(
        "--expense-home",
        help="底稿填充助手目录（需含 expense-core.js 与 vendor/xlsx.full.min.js）",
    )
    excel.add_argument("--node", help="Node.js 可执行文件；默认 PATH 或 WORKPAPER_NODE")
    excel.add_argument(
        "--allow-expense-warnings",
        action="store_true",
        help="expense 计划有低置信度归属或自检未通过时仍继续写入（不建议）",
    )
    excel.add_argument(
        "--require-tie",
        action="store_true",
        help="subject/expense 严格门禁：assessment 未达到 clean 时把原本通过的结果改为失败（不改变已有失败退出码）",
    )

    subjects = subparsers.add_parser("subjects", help="列出底稿模板或检查具体版本的可填行列")
    subjects.add_argument("--template", help="2024 原版 xlsx 模板")
    subjects.add_argument("--compact", action="store_true", help="以单行 JSON 返回全部查询字段")

    draft = subparsers.add_parser("draft-subject", help="从余额表或序时账生成科目配置草稿")
    draft.add_argument("--template", required=True, help="已登记的科目模板")
    draft.add_argument("--data", required=True, help="账簿工作簿")
    draft.add_argument("--source-sheet", help="工作簿内有多个候选表时明确指定来源表")
    draft.add_argument("--balance", action="append", metavar="表名!行号=编码",
                       help="已核对的目标行和科目编码，可重复指定")
    draft.add_argument("--journal", action="append", metavar="表名!行号=方向:编码[,编码]",
                       help="序时账方向填借或贷，可重复指定目标行，与 --balance 二选一")
    draft.add_argument("--period-end", help="目录截止日，序时账必填，如 2026-12-31")
    draft.add_argument("--profile-out", help="可选，另存为新 JSON 文件，不覆盖已有配置")
    draft.add_argument("--compact", action="store_true", help="单行 JSON 输出")

    evidence = subparsers.add_parser("draft-eq-evidence", help="盘点附件并按明确行号生成 EQ 索引草稿")
    evidence.add_argument("--scans", required=True, help="附件目录或 RAR")
    evidence.add_argument("--template", help="已有明细的 EQ 工作簿")
    evidence.add_argument("--bind", action="append", help="已核对的索引=行号，可重复")
    evidence.add_argument("--extract", action="store_true", help="离线抽取脱敏候选字段并单列冲突、重复、缺页与低置信度（未确认值绝不自动写入）")
    evidence.add_argument("--profile-out", help="另存为新的 cells JSON 文件")
    evidence.add_argument("--verifier", help="快速审核工具目录")
    evidence.add_argument("--compact", action="store_true", help="单行 JSON 输出")

    eq = subparsers.add_parser("check-eq", help="只读核对固定资产卡片、明细、审定表与报表")
    eq.add_argument("--workpaper", required=True, help="已有 EQ 底稿")
    eq.add_argument("--cards", required=True, help="固定资产卡片台账")
    eq.add_argument("--statement", required=True, help="含资产负债表的财报")
    eq.add_argument("--period-end", required=True, help="本次核对截止日")
    eq.add_argument("--compact", action="store_true", help="单行 JSON 输出")

    drafts = subparsers.add_parser("draft-batch", help="批量生成科目配置与 fill-batch 清单")
    drafts.add_argument("--manifest", required=True, help="包含 jobs 的配置请求 JSON")
    drafts.add_argument("--out-dir", required=True, help="存放配置和 jobs.json 的新目录")
    drafts.add_argument("--compact", action="store_true", help="单行 JSON 输出")

    preflight = subparsers.add_parser(
        "preflight-signoff",
        help="只读预检原模板空白副本的既有错格，按已证实根因给出签认建议（不写文件、不启动 Excel）",
    )
    preflight.add_argument(
        "--template",
        action="append",
        help="2024 原版 xlsx/xlsm 模板，可重复传多份；仅 1 份时返回单份结果",
    )
    preflight.add_argument(
        "--manifest",
        help="批量签认预检清单 JSON：{\"templates\":[...]}、{\"jobs\":[{\"template\":...}]} 或数组；相对路径相对清单所在目录",
    )
    preflight.add_argument("--compact", action="store_true", help="以单行 JSON 输出")

    repair_quotes = subparsers.add_parser(
        "repair-quotes",
        help="修复工作副本公式中未加引号的中文弯引号（单份或批量，不修改原模板）",
    )
    repair_quotes.add_argument(
        "--template",
        action="append",
        help="2024 原版 xlsx/xlsm 模板，可重复传多份；与 --out-dir 连用时保持原文件名",
    )
    repair_quotes.add_argument("--out", help="修复副本输出路径（--dry-run 时可省略）")
    repair_quotes.add_argument(
        "--out-dir",
        dest="out_dir",
        help="批量修复输出目录：每份模板按原文件名写入该目录",
    )
    repair_quotes.add_argument(
        "--manifest",
        help="批量修复清单 JSON：{\"jobs\":[{\"template\":...,\"out\":...}]} 或数组；相对路径相对清单所在目录",
    )
    repair_quotes.add_argument("--overwrite", action="store_true", help="允许覆盖已有的输出文件")
    repair_quotes.add_argument("--dry-run", action="store_true", help="只扫描并报告，不写任何文件")
    repair_quotes.add_argument("--compact", action="store_true", help="以单行 JSON 输出")

    triage = subparsers.add_parser(
        "triage",
        help="只读项目预检与路线分流规划：单次识别每份模板，给出 5 条互斥路线与修复计划（不写文件、不启动 Excel）",
    )
    triage.add_argument(
        "--template",
        action="append",
        help="2024 原版 xlsx/xlsm 模板，可重复传多份",
    )
    triage.add_argument(
        "--dir",
        help="递归扫描目录下的 .xlsx/.xlsm（跳过 ~$ 开头的 Excel 临时锁文件）",
    )
    triage.add_argument(
        "--manifest",
        help="预检清单 JSON：{\"templates\":[...]}、{\"jobs\":[{\"template\":...}]} 或数组；相对路径相对清单所在目录",
    )
    triage.add_argument(
        "--policy",
        choices=["strict", "repair-quotes"],
        default="strict",
        help="事务所口径：strict 严格不改原模板公式（默认）；repair-quotes 规划受控修复副本修弯引号，仍不改原模板",
    )
    triage.add_argument(
        "--repaired-out-dir",
        dest="repaired_out_dir",
        help="仅写入 repairManifest 计划的修复副本输出目录；triage 绝不创建该目录或写任何文件",
    )
    triage.add_argument("--compact", action="store_true", help="以单行 JSON 输出")

    fill_batch = subparsers.add_parser(
        "fill-batch",
        help="按 manifest 批量填写多份 Excel 底稿（cells/subject/expense 可混批），共享批量写入与审核",
    )
    fill_batch.add_argument("--manifest", required=True, help="批量任务 manifest JSON")
    fill_batch.add_argument("--dry-run", action="store_true", help="只规划每个任务，不写任何输出文件")
    fill_batch.add_argument("--overwrite", action="store_true", help="允许覆盖已有的输出文件")
    fill_batch.add_argument(
        "--no-verify",
        action="store_true",
        help="只填写，不执行填后审核（subject 任务仍会被拒绝）",
    )
    fill_batch.add_argument(
        "--require-tie",
        action="store_true",
        help="对全部 subject/expense 任务启用严格门禁（可由单任务 requireTie 叠加；cells 会被拒绝）",
    )
    fill_batch.add_argument(
        "--compact",
        action="store_true",
        help="单行 JSON，并去掉每个结果的 assessment.steps 明细",
    )
    fill_batch.add_argument(
        "--summary", action="store_true",
        help="单行输出逐项状态、审核例外及数量摘要，省略完整计划与命令。默认返回原报告。",
    )
    fill_batch.add_argument("--verifier", help="workpaper-verifier 仓库或 audit_verify.py 路径")
    fill_batch.add_argument(
        "--expense-home",
        help="底稿填充助手目录（需含 expense-core.js 与 vendor/xlsx.full.min.js）",
    )
    fill_batch.add_argument("--node", help="Node.js 可执行文件；默认 PATH 或 WORKPAPER_NODE")
    fill_batch.add_argument(
        "--allow-expense-warnings",
        action="store_true",
        help="允许 expense 计划在低置信度归属或自检未通过时继续",
    )
    fill_batch.add_argument("--cache-dir", help="模板指纹缓存目录")
    fill_batch.add_argument(
        "--excel-daemon",
        action="store_true",
        help="按需复用本机串行 Excel COM 守护进程（也可用 WORKPAPER_EXCEL_DAEMON=1 启用；不可用时自动回退一次性调用）",
    )
    fill_batch.add_argument(
        "--excel-chunk-size",
        type=int,
        default=None,
        help="单次 Excel COM 批处理分块上限，默认 25；大批量自动串行分块以防 COM 内存膨胀",
    )

    verify_word = subparsers.add_parser(
        "verify-word",
        help="对已生成的 Word 文件单独执行填后审核",
    )
    verify_word.add_argument("--template", required=True, help="Word 模板路径")
    verify_word.add_argument("--output-dir", required=True, help="生成文件所在目录")
    verify_word.add_argument("--stale-year", action="append", help="待拦截旧年份")
    verify_word.add_argument("--forbid-text", action="append", help="必须消失的模板示例文字")
    verify_word.add_argument("--allow-unchanged", action="store_true", help="不比较正文是否与模板完全相同")
    verify_word.add_argument("--expected-count", type=int, help="期望的 .docx 数量")

    auto_cmd = subparsers.add_parser(
        "auto",
        help="零清单一键自动填写：扫描账簿、自动选修订版/原版模板、可选自动挂接 _xll.* 签收并批量填写审核",
    )
    auto_cmd.add_argument("--data", action="append", required=True, help="账簿 Excel 或所在目录，可重复")
    auto_cmd.add_argument("--out-dir", dest="out_dir", required=True, help="交付底稿输出目录（不改原模板）")
    auto_cmd.add_argument("--template-dir", dest="template_dir", help="原版 2024 模板目录（或 env WORKPAPER_TEMPLATE_DIR）")
    auto_cmd.add_argument("--repaired-dir", dest="repaired_dir", help="修订版模板副本目录（或 env WORKPAPER_REPAIRED_DIR）")
    auto_cmd.add_argument("--codes", action="append", help="仅处理指定科目编码（逗号分隔或重复）；省略则自动匹配账簿内全部支持科目")
    auto_cmd.add_argument("--standard", choices=["new", "old"], default="new", help="双版本模板默认选新准则还是旧准则")
    auto_cmd.add_argument("--company", help="被审计单位名称（省略则尝试从表头自动识别）")
    auto_cmd.add_argument("--period-end", dest="period_end", help="截止日 YYYY-MM-DD（省略则尝试从表头自动识别）")
    auto_cmd.add_argument("--signoff-xll", dest="signoff_xll", action="store_true", help="对已验证纯 _xll.* 模板自动挂接精确 acceptedExistingErrors")
    auto_cmd.add_argument("--verifier", help="workpaper-verifier 仓库或 audit_verify.py 路径")
    auto_cmd.add_argument("--dry-run", action="store_true", help="只自动识别与规划，不写任何底稿")
    auto_cmd.add_argument("--overwrite", action="store_true", help="允许覆盖输出目录已有同名底稿")
    auto_cmd.add_argument("--no-daemon", action="store_true", help="禁用自动 --excel-daemon 加速")
    auto_cmd.add_argument("--compact", action="store_true", help="以单行 JSON 输出")

    excel_daemon = subparsers.add_parser(
        "excel-daemon",
        help="管理 workpaper-verifier 的按需常驻 Excel COM 守护进程",
    )
    excel_daemon.add_argument(
        "action",
        choices=["start", "stop", "status", "ping"],
        help="启动、停止、查看状态或探测守护进程",
    )
    excel_daemon.add_argument("--idle-timeout", type=int, help="空闲自动回收秒数（仅 start）")
    excel_daemon.add_argument("--verifier", help="workpaper-verifier 仓库或 audit_verify.py 路径")
    excel_daemon.add_argument("--pipe-name", help="守护进程管道名")
    excel_daemon.add_argument("--compact", action="store_true", help="以单行 JSON 输出")
    return parser


def _compact_payload(payload: dict[str, Any]) -> dict[str, Any]:
    """Return a copy without the large, duplicated assessment.steps detail."""
    if not isinstance(payload, dict):
        return payload
    compacted = dict(payload)
    assessment = compacted.get("assessment")
    if isinstance(assessment, dict) and "steps" in assessment:
        assessment = dict(assessment)
        assessment.pop("steps", None)
        compacted["assessment"] = assessment
    return compacted


def _emit(payload: dict[str, Any], *, compact: bool = False) -> None:
    if compact:
        text = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    else:
        text = json.dumps(payload, ensure_ascii=False, indent=2)
    try:
        sys.stdout.write(text + "\n")
    except UnicodeEncodeError:
        sys.stdout.buffer.write((text + "\n").encode("utf-8"))


def _word_verify_from_args(args: argparse.Namespace) -> dict[str, Any]:
    from .docx_scan import verify_word_outputs
    from .runner import parse_year_args

    output_dir = Path(args.output_dir).expanduser().resolve()
    outputs = sorted(output_dir.rglob("*.docx")) if output_dir.is_dir() else []
    result = verify_word_outputs(
        args.template,
        outputs,
        stale_years=parse_year_args(args.stale_year),
        forbidden_terms=args.forbid_text or (),
        allow_unchanged=args.allow_unchanged,
        expected_count=args.expected_count,
    )
    result["command"] = "verify-word"
    return result


def dispatch(args: argparse.Namespace) -> tuple[dict[str, Any], int]:
    if args.subcommand == "draft-eq-evidence":
        from .eq_draft import draft_eq_from_args

        payload = draft_eq_from_args(args)
        return payload, payload["exitCode"]
    if args.subcommand == "check-eq":
        from .check_eq import check_eq_from_args

        payload = check_eq_from_args(args)
        return payload, payload["exitCode"]
    if args.subcommand == "draft-batch":
        from .draft_batch import draft_batch_from_args

        payload = draft_batch_from_args(args)
        return payload, payload["exitCode"]
    if args.subcommand == "draft-subject":
        from .draft_subject import draft_from_args

        payload = draft_from_args(args)
        return payload, payload["exitCode"]
    if args.subcommand == "subjects":
        from .errors import _FillError
        from .subjects import describe

        try:
            return describe(args.template), 0
        except _FillError as exc:
            return {"passed": False, "failures": [{"type": exc.failure_type, "message": exc.message}]}, 2
    if args.subcommand == "preflight-signoff":
        from .preflight_signoff import suggest_signoff_from_args

        payload = suggest_signoff_from_args(args)
        return payload, int(payload.get("exitCode", 0 if payload.get("passed") else 1))
    if args.subcommand == "repair-quotes":
        from .quote_repair import repair_workbook_quotes_from_args

        payload = repair_workbook_quotes_from_args(args)
        return payload, int(payload.get("exitCode", 0 if payload.get("passed") else 1))
    if args.subcommand == "triage":
        from .triage import triage_from_args

        payload = triage_from_args(args)
        return payload, int(payload.get("exitCode", 0 if payload.get("passed") else 1))
    if args.subcommand == "auto":
        from .auto_run import auto_from_args

        payload = auto_from_args(args)
        return payload, int(payload.get("exitCode", 0 if payload.get("passed") else 1))
    if args.subcommand == "fill-batch":
        from .batch_fill import fill_excel_batch_from_args

        payload = fill_excel_batch_from_args(args)
        return payload, int(
            payload.get("exitCode", 0 if payload.get("passed") else 1)
        )
    if args.subcommand == "fill":
        template = Path(args.template).expanduser()
        suffix = template.suffix.lower()
        if suffix == ".docx":
            if getattr(args, "require_tie", False):
                return {
                    "command": "fill",
                    "passed": False,
                    "exitCode": 2,
                    "failures": [
                        {
                            "type": "require_tie_unsupported",
                            "message": "--require-tie 仅支持 subject/expense Excel profile，不适用于 Word。",
                        }
                    ],
                }, 2
            from .word_fill import fill_word_from_args

            payload = fill_word_from_args(args)
            return payload, int(payload.get("exitCode", 0 if payload.get("passed") else 1))
        if suffix in {".xlsx", ".xlsm"}:
            from .excel_fill import fill_excel_from_args

            payload = fill_excel_from_args(args)
            return payload, int(payload.get("exitCode", 0 if payload.get("passed") else 1))
        return {
            "command": "fill",
            "passed": False,
            "failures": [
                {
                    "type": "unsupported_template",
                    "message": f"不支持的模板类型：{suffix or '无扩展名'}；目前支持 .docx / .xlsx / .xlsm。",
                }
            ],
        }, 2
    if args.subcommand == "verify-word":
        payload = _word_verify_from_args(args)
        return payload, 0 if payload.get("passed") else 1
    if args.subcommand == "excel-daemon":
        from .excel_daemon import manage_excel_daemon_from_args

        payload = manage_excel_daemon_from_args(args)
        return payload, int(payload.get("exitCode", 0 if payload.get("passed") else 1))
    return {"passed": False, "failures": [{"type": "unknown_command"}]}, 2


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = None
    try:
        args = parser.parse_args(argv)
        payload, code = dispatch(args)
    except ValueError as exc:
        payload = {
            "command": None,
            "passed": False,
            "failures": [{"type": "argument_error", "message": str(exc)}],
        }
        code = 2
    except Exception as exc:  # keep CLI contract: JSON on stdout for automation
        if os.environ.get("WORKPAPER_QUICKFILL_DEBUG"):
            raise
        payload = {
            "command": "unknown",
            "passed": False,
            "failures": [{"type": "unexpected_error", "message": f"{type(exc).__name__}: {exc}"}],
        }
        code = 2
    compact = bool(getattr(args, "compact", False))
    if getattr(args, "summary", False) and args.subcommand == "fill-batch":
        from .batch_summary import summarize_batch

        payload = summarize_batch(payload)
        compact = True
    elif compact and args.subcommand == "fill":
        payload = _compact_payload(payload)
    elif compact and args.subcommand == "fill-batch":
        payload = dict(payload)
        results = payload.get("results")
        if isinstance(results, list):
            payload["results"] = [
                _compact_payload(item) if isinstance(item, dict) else item
                for item in results
            ]
    _emit(payload, compact=compact)
    return code


if __name__ == "__main__":
    raise SystemExit(main())
