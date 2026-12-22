# -*- coding: utf-8 -*-
"""Word 模板批量生成工具 - 命令行入口（CLI，v3 全功能版）。"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import List, Optional, Sequence

from core import (
    DETECTION_MODES,
    FORMAT_OPTIONS,
    GenerationConfig,
    RULE_SOURCE_LABELS,
    TextReplaceRule,
    apply_profile_to_slots,
    apply_profile_to_text_rules,
    auto_detect_template,
    batch_generate,
    count_text_rule_matches,
    load_excel_data,
    load_profile,
    save_profile,
    scan_docx_highlights,
    suggest_filename_pattern,
)


def parse_manual_rule(spec: str) -> TextReplaceRule:
    """解析命令行手动规则参数，格式：'原模板文字=Excel列名' 或 '原模板文字=Excel列名:格式'。"""
    if "=" not in spec:
        raise ValueError(f"手动规则格式错误（应为 原模板文字=Excel列名[:格式]）：{spec}")
    find_text, right = spec.split("=", 1)
    find_text = find_text.strip()
    right = right.strip()
    if not find_text or not right:
        raise ValueError(f"手动规则的查找文本与列名均不能为空：{spec}")

    fmt = "text"
    column = right
    if ":" in right:
        cand_col, cand_fmt = right.rsplit(":", 1)
        if cand_fmt.strip() in FORMAT_OPTIONS:
            column = cand_col.strip()
            fmt = cand_fmt.strip()

    return TextReplaceRule(
        find_text=find_text,
        column=column,
        fmt=fmt,
        enabled=True,
        source="manual",
    )


def _parse_merge_columns(raw_values: Sequence[str]) -> List[str]:
    cols: List[str] = []
    for raw in raw_values:
        for part in str(raw).replace("，", ",").split(","):
            col = part.strip()
            if col and col not in cols:
                cols.append(col)
    return cols


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="word-batch-generator",
        description="根据 Excel 清单自动识别或手动指定替换 Word 模板内容并批量输出独立 .docx 文件（100% 离线）。",
    )
    parser.add_argument("-t", "--template", required=True, help="Word 模板文件路径（.docx）")
    parser.add_argument("-e", "--excel", required=True, help="Excel 清单文件路径（.xlsx）")
    parser.add_argument("-o", "--output", required=True, help="输出文件夹路径")
    parser.add_argument("--sheet", default=None, help="指定 Excel 工作表名称（默认使用当前活动表）")
    parser.add_argument("--header-row", type=int, default=1, help="Excel 表头所在行号（默认 1）")
    parser.add_argument(
        "--mode",
        choices=list(DETECTION_MODES.keys()),
        default="auto",
        help="识别模式：auto（智能自动，默认）、highlight（黄色高亮）、sample（无高亮样本反推）、placeholder（{{占位符}}）、manual（仅手动规则）",
    )
    parser.add_argument(
        "--sample-row",
        type=int,
        default=None,
        help="无高亮样本反推模式下手动指定基准 Excel 行号（默认自动搜索最匹配行）",
    )
    parser.add_argument(
        "--rule",
        action="append",
        default=[],
        help="追加手动指定替换规则，可重复多次。格式：'原模板文字=Excel列名' 或 '原模板文字=Excel列名:rmb_upper'",
    )
    parser.add_argument(
        "--filename-pattern",
        default=None,
        help="输出文件名模板，例如 '{索引号}_{单位名称-最新名称}'（默认自动推荐）",
    )
    parser.add_argument(
        "--group-by",
        default="",
        help="按指定列名分文件夹存放，例如 '单位名称-最新名称'（默认平铺输出）",
    )
    parser.add_argument(
        "--merge-by",
        action="append",
        default=[],
        help="一对多多行合并：按指定列（可逗号分隔或重复传入）把多条明细合并进同一份 Word 的明细表格，如 --merge-by '单位名称-最新名称,函证抬头'",
    )
    parser.add_argument(
        "--merge-print",
        action="store_true",
        help="同时将所有生成的 Word 合并为一份带分页符的《全部合并打印版.docx》",
    )
    parser.add_argument(
        "--export-pdf",
        action="store_true",
        help="同时调用本机 Word 或 WPS 批量导出 PDF（保存到输出目录的 PDF导出 文件夹）",
    )
    parser.add_argument(
        "--export-ledger",
        action="store_true",
        help="同时导出审计底稿级《发函控制清单.xlsx》",
    )
    parser.add_argument(
        "--skip-hidden",
        action="store_true",
        help="跳过 Excel 中被筛选隐藏的行（默认生成全部非空行）",
    )
    parser.add_argument(
        "--keep-highlight",
        action="store_true",
        help="保留黄色高亮标记（默认清除全部黄色高亮）",
    )
    parser.add_argument(
        "--profile",
        default=None,
        help="加载已保存的 JSON 映射配置方案（兼容 v1/v2）",
    )
    parser.add_argument(
        "--save-profile",
        default=None,
        help="将本次识别/使用的映射与替换规则另存为 JSON 文件，方便以后复用",
    )
    parser.add_argument(
        "--inspect",
        action="store_true",
        help="仅预览自动识别与手动替换规则，不实际生成文件",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    dataset = load_excel_data(
        args.excel,
        sheet_name=args.sheet,
        header_row=args.header_row,
    )

    profile_options = {}
    mappings = []
    text_rules: List[TextReplaceRule] = []
    resolved_mode = args.mode
    sample_row_no = args.sample_row
    summary_msg = ""

    if args.profile:
        prof = load_profile(args.profile)
        profile_options = prof.get("options", {})
        slots = scan_docx_highlights(args.template)
        mappings = apply_profile_to_slots(slots, prof.get("mappings", []), dataset.headers)
        text_rules = apply_profile_to_text_rules(
            prof.get("text_rules", []), dataset.headers, docx_path=args.template
        )
        resolved_mode = profile_options.get("detect_mode", "highlight" if mappings else "manual")
        sample_row_no = profile_options.get("sample_row_number", args.sample_row)
        summary_msg = f"已加载配置方案（高亮槽位 {len(mappings)} 处，文本/手动规则 {len(text_rules)} 条）"
    else:
        detected = auto_detect_template(
            args.template,
            dataset,
            mode=args.mode,
            sample_row_number=args.sample_row,
        )
        resolved_mode = detected.resolved_mode
        mappings = detected.mappings
        text_rules = list(detected.text_rules)
        sample_row_no = detected.sample_row_number
        summary_msg = detected.summary_message

    if args.rule:
        manual_rules = [parse_manual_rule(spec) for spec in args.rule]
        text_rules.extend(manual_rules)
        count_text_rule_matches(args.template, text_rules)

    filename_pattern = (
        args.filename_pattern
        or profile_options.get("filename_pattern")
        or suggest_filename_pattern(dataset, mappings, text_rules)
    )
    group_by = args.group_by or profile_options.get("group_by_column", "")
    merge_cols = _parse_merge_columns(args.merge_by) or list(
        profile_options.get("merge_group_columns") or []
    )
    skip_hidden = bool(args.skip_hidden or profile_options.get("skip_hidden_rows", False))
    remove_highlights = not args.keep_highlight
    export_merged_print = bool(
        args.merge_print or profile_options.get("export_merged_print_docx", False)
    )
    export_pdf = bool(args.export_pdf or profile_options.get("export_pdf", False))
    export_ledger = bool(args.export_ledger or profile_options.get("export_ledger", False))

    print(f"模板文件：{args.template}")
    print(f"识别模式：{DETECTION_MODES.get(resolved_mode, resolved_mode)}")
    if summary_msg:
        print(f"识别结果：{summary_msg}")
    print(
        f"清单工作表：{dataset.active_sheet}（共 {len(dataset.rows)} 行，可见 {dataset.visible_count} 行，隐藏 {dataset.hidden_count} 行）"
    )
    if merge_cols:
        print(f"一对多合并列：{' + '.join(merge_cols)}")

    if mappings:
        print(f"黄色高亮槽位映射（{len(mappings)} 处）：")
        for m in mappings:
            col_disp = m.column if (m.enabled and m.column) else "（仅去高亮，不替换）"
            prefix_disp = f"前缀='{m.prefix}' " if m.prefix else ""
            print(
                f"  [{m.slot_id + 1}] {m.location} | 原文='{m.original_text}' -> {prefix_disp}列='{col_disp}' 格式={m.fmt}"
            )

    if text_rules:
        print(f"文本/手动替换规则（{len(text_rules)} 条）：")
        for idx, r in enumerate(text_rules, start=1):
            src = RULE_SOURCE_LABELS.get(r.source, r.source)
            col_disp = r.column if (r.enabled and r.column) else "（已禁用）"
            print(
                f"  [{idx}] [{src}] 命中 {r.match_count} 处 | 原文='{r.find_text}' -> 列='{col_disp}' 格式={r.fmt}"
            )

    if args.save_profile:
        save_profile(
            args.save_profile,
            mappings,
            options={
                "sheet_name": dataset.active_sheet,
                "header_row": args.header_row,
                "detect_mode": resolved_mode,
                "sample_row_number": sample_row_no,
                "filename_pattern": filename_pattern,
                "group_by_column": group_by,
                "merge_group_columns": merge_cols,
                "skip_hidden_rows": skip_hidden,
                "remove_highlights": remove_highlights,
                "export_merged_print_docx": export_merged_print,
                "export_pdf": export_pdf,
                "export_ledger": export_ledger,
            },
            text_rules=text_rules,
        )
        print(f"已保存配置方案：{args.save_profile}")

    if args.inspect:
        print(f"推荐文件名模板：{filename_pattern}")
        return 0

    cfg = GenerationConfig(
        template_path=args.template,
        excel_path=args.excel,
        output_dir=args.output,
        mappings=mappings,
        text_rules=text_rules,
        sheet_name=dataset.active_sheet,
        header_row=args.header_row,
        filename_pattern=filename_pattern,
        group_by_column=group_by,
        merge_group_columns=merge_cols,
        skip_hidden_rows=skip_hidden,
        remove_highlights=remove_highlights,
        export_merged_print_docx=export_merged_print,
        export_pdf=export_pdf,
        export_ledger=export_ledger,
    )

    summary = batch_generate(cfg)
    print(
        f"\n生成完成：总计 {summary.total} 份，成功 {summary.succeeded} 份，失败 {summary.failed} 份。"
    )
    print(f"输出目录：{Path(summary.output_dir).resolve()}")
    if summary.merged_print_path:
        print(f"合并打印总档：{summary.merged_print_path}")
    if summary.pdf_dir or summary.pdf_error:
        if summary.pdf_succeeded:
            print(
                f"PDF 导出（{summary.pdf_engine}）：成功 {summary.pdf_succeeded} 份，失败 {summary.pdf_failed} 份 -> {summary.pdf_dir}"
            )
        if summary.pdf_error:
            print(f"PDF 导出提示：{summary.pdf_error}")
    if summary.ledger_path:
        print(f"发函控制清单：{summary.ledger_path}")

    if summary.failed > 0:
        for item in summary.items:
            if item.status != "ok":
                print(f"  [失败] Excel 第 {item.row_number} 行：{item.message}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
