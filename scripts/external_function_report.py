#!/usr/bin/env python3
"""Rebuild the read-only external-function review evidence and markdown report.

The script reads the registered original templates, follows workbook
relationships and scans actual worksheet formulas.  It compares the blank-copy
recalculation evidence with the errors already cached in the original workbook
to isolate newly introduced error cells.  It never modifies a template, an add-in
or an acceptance record.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from workpaper_quickfill.external_functions import scan_external_functions
from workpaper_quickfill.quote_preflight import _local, _worksheet_parts

CATALOG_PATH = ROOT / "workpaper_quickfill" / "subject_layouts.json"
ERRORS_PATH = ROOT / "workpaper_quickfill" / "blank_errors.json"
EVIDENCE_PATH = ROOT / "docs" / "external-function-evidence.json"
REPORT_PATH = ROOT / "docs" / "external-function-review.md"
TEMPLATE_ROOT = Path(
    os.environ.get(
        "WQF_TEMPLATE_ROOT",
        str(ROOT.parent / "templates-2024"),
    )
)

_CELL = re.compile(r"([A-Za-z]{1,3})([0-9]+)")


def _read_json(path: Path):
    return json.loads(path.read_text("utf-8"))


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _sorted_counts(counter: Counter) -> dict[str, int]:
    return {
        name: count
        for name, count in sorted(counter.items(), key=lambda item: (-item[1], item[0]))
    }


def _workbook_files(root: Path) -> list[Path]:
    return sorted(
        path
        for path in root.rglob("*.xlsx")
        if not path.name.startswith("~$")
    )


def _find_templates(
    catalog: dict, root: Path, workbooks: list[Path] | None = None
) -> dict[str, Path]:
    if workbooks is None:
        workbooks = _workbook_files(root)
    candidates: dict[str, list[Path]] = {}
    for path in workbooks:
        candidates.setdefault(path.name, []).append(path)
    found: dict[str, Path] = {}
    missing = []
    for key, item in catalog.items():
        paths = candidates.get(item["name"], [])
        matches = [path for path in paths if _sha256(path) == key]
        if len(matches) == 1:
            found[key] = matches[0]
        else:
            missing.append((key[:12], item["name"], len(matches), len(paths)))
    if missing:
        detail = "；".join(
            f"{template_id} {name}（匹配 {matched}，同名候选 {total}）"
            for template_id, name, matched, total in missing
        )
        raise ValueError(f"找不到按完整 SHA-256 唯一匹配的原版模板：{detail}")
    return found


def _cached_errors_and_sheet_order(path: Path) -> tuple[list[str], set[str]]:
    order: list[str] = []
    errors: set[str] = set()
    with zipfile.ZipFile(path) as archive:
        for sheet_name, part in _worksheet_parts(archive):
            order.append(sheet_name)
            root = ET.fromstring(archive.read(part))
            for cell in root.iter():
                if _local(cell.tag) != "c" or cell.get("t") != "e":
                    continue
                address = cell.get("r")
                if address:
                    errors.add(f"{sheet_name}!{address}")
    return order, errors


def _normalize_errors(errors: dict, sheet_order: list[str]) -> dict[tuple[str, str], str]:
    lookup = {name.casefold(): name for name in sheet_order}
    normalized: dict[tuple[str, str], str] = {}
    for address, error in errors.items():
        sheet, separator, cell = address.rpartition("!")
        if not separator:
            raise ValueError(f"错误证据地址缺少工作表：{address!r}")
        match = _CELL.fullmatch(cell.replace("$", ""))
        if match is None:
            raise ValueError(f"错误证据地址无效：{address!r}")
        canonical_sheet = lookup.get(sheet.casefold(), sheet)
        normalized[(canonical_sheet, f"{match.group(1).upper()}{match.group(2)}")] = error
    if len(normalized) != len(errors):
        raise ValueError("错误证据中存在重复或大小写不唯一的地址。")
    return normalized


def _cell_order(
    sheet: str,
    cell: str,
    sheet_order: list[str],
) -> tuple[int, int, int, str, str]:
    match = _CELL.fullmatch(cell)
    if match is None:
        row = column = 10**9
    else:
        letters, row_text = match.groups()
        row = int(row_text)
        column = 0
        for character in letters.upper():
            column = column * 26 + ord(character) - 64
    index = sheet_order.index(sheet) if sheet in sheet_order else len(sheet_order)
    return index, row, column, sheet, cell


def _build_version_record(
    key: str,
    item: dict,
    scan: dict,
    sheet_order: list[str],
    normalized_new: dict[tuple[str, str], str],
) -> dict:
    classification = scan["errorClassification"]
    category_by_key: dict[tuple[str, str], tuple[str, dict]] = {}
    for category in ("directCall", "possibleUpstream", "unknownCause"):
        for entry in classification[category]:
            category_by_key[(entry["sheet"], entry["cell"])] = (category, entry)

    entries = []
    for cell_key, error in normalized_new.items():
        found = category_by_key.get(cell_key)
        if found is None:
            raise ValueError(
                f"新增错误未被分类：{item['name']} {cell_key[0]}!{cell_key[1]}"
            )
        category, entry = found
        if entry["error"] != error:
            raise ValueError(
                f"新增错误类型不一致：{item['name']} {cell_key[0]}!{cell_key[1]}"
            )
        item_entry = {
            "sheet": cell_key[0],
            "cell": cell_key[1],
            "error": error,
            "category": category,
        }
        if category == "directCall":
            item_entry["functions"] = list(entry["functions"])
        elif category == "possibleUpstream":
            item_entry["rootDirectCalls"] = list(entry["rootDirectCalls"])
        entries.append(item_entry)
    entries.sort(key=lambda entry: _cell_order(entry["sheet"], entry["cell"], sheet_order))

    function_counts: Counter[str] = Counter()
    for call in scan["calls"]:
        for name in call["functions"]:
            function_counts[name] += 1
    classification_counts = Counter(entry["category"] for entry in entries)
    error_types = Counter(entry["error"] for entry in entries)
    return {
        "templateId": key[:12],
        "sha256": key,
        "code": item["code"],
        "name": item["name"],
        "newErrorCount": len(entries),
        "newErrorTypes": _sorted_counts(error_types),
        "classificationCounts": {
            "directCall": classification_counts["directCall"],
            "possibleUpstream": classification_counts["possibleUpstream"],
            "unknownCause": classification_counts["unknownCause"],
        },
        "directCallCount": len(scan["calls"]),
        "directCallFunctionCellCounts": _sorted_counts(function_counts),
        "calls": scan["calls"],
        "newErrors": entries,
    }


def build_evidence(template_root: Path = TEMPLATE_ROOT) -> dict:
    catalog = _read_json(CATALOG_PATH)
    known_errors = _read_json(ERRORS_PATH)
    workbooks = _workbook_files(template_root)
    templates = _find_templates(catalog, template_root, workbooks)
    registered_paths = set(templates.values())
    unregistered_paths = [
        path for path in workbooks if path not in registered_paths
    ]

    total_calls = 0
    call_versions = 0
    function_counts: Counter[str] = Counter()
    calls_in_new_errors = 0
    new_error_cells = 0
    new_error_types: Counter[str] = Counter()
    new_error_classification: Counter[str] = Counter()
    all_known_cells = 0
    all_known_versions = 0
    all_known_classification: Counter[str] = Counter()
    versions = []

    for key, item in catalog.items():
        path = templates[key]
        sheet_order, original_errors = _cached_errors_and_sheet_order(path)
        template_errors = known_errors.get(key)
        if template_errors is None:
            new_errors = None
            normalized_new: dict[tuple[str, str], str] = {}
        else:
            new_errors = {
                address: error
                for address, error in template_errors.items()
                if address not in original_errors
            }
            normalized_new = _normalize_errors(new_errors, sheet_order)
        scan = scan_external_functions(path, template_errors)
        if scan["calls"]:
            call_versions += 1
        total_calls += len(scan["calls"])
        for call in scan["calls"]:
            for name in call["functions"]:
                function_counts[name] += 1
            if (call["sheet"], call["cell"]) in normalized_new:
                calls_in_new_errors += 1

        if template_errors is not None:
            all_known_versions += 1
            all_known_cells += len(template_errors)
            classification = scan["errorClassification"]
            for category in ("directCall", "possibleUpstream", "unknownCause"):
                all_known_classification[category] += len(classification[category])

        if new_errors:
            record = _build_version_record(key, item, scan, sheet_order, normalized_new)
            versions.append(record)
            new_error_cells += record["newErrorCount"]
            new_error_types.update(record["newErrorTypes"])
            new_error_classification.update(record["classificationCounts"])

    unregistered_call_cells = 0
    unregistered_call_versions = 0
    unregistered_function_counts: Counter[str] = Counter()
    unregistered_rows = []
    for path in unregistered_paths:
        root_scan = scan_external_functions(path, None)
        calls = root_scan["calls"]
        if not calls:
            continue
        file_functions: Counter[str] = Counter()
        for call in calls:
            for name in call["functions"]:
                file_functions[name] += 1
        unregistered_call_versions += 1
        unregistered_call_cells += len(calls)
        unregistered_function_counts.update(file_functions)
        unregistered_rows.append(
            {
                "relativePath": path.relative_to(template_root).as_posix(),
                "name": path.name,
                "directCallCells": len(calls),
                "functionCellCounts": _sorted_counts(file_functions),
            }
        )
    unregistered_rows.sort(
        key=lambda row: (-row["directCallCells"], row["relativePath"])
    )
    root_function_counts = function_counts + unregistered_function_counts

    versions.sort(key=lambda record: (record["code"], record["name"], record["sha256"]))
    return {
        "generatedOn": date.today().isoformat(),
        "generatedBy": "scripts/external_function_report.py",
        "scope": (
            "新增错误子集逐格复核；130 个登记科目版本直接调用扫描；"
            "模板根目录全部 .xlsx 的直接调用补充扫描"
        ),
        "method": {
            "templateMatch": (
                "按 subject_layouts.json 的完整 SHA-256 重新计算每个模板文件指纹，"
                "只使用唯一匹配的版本。"
            ),
            "newErrors": (
                "workpaper_quickfill/blank_errors.json 按完整指纹匹配后，减去原版"
                "工作表 XML 中本身缓存为错误类型（t=\"e\"）的格。"
            ),
            "formulaRead": (
                "通过 workbook.xml 关系定位工作表 XML；共享公式按主格公式平移到"
                "跟随格；合并区域非锚点格的公式同样读取；双引号字符串与带引号的"
                "工作表名不当作函数调用；表名原样保留。"
            ),
            "classification": (
                "directCall：自身公式调用 _xll.*；possibleUpstream：公式中的单元格/"
                "区域静态引用可到达一个自身有已知空白重算错误的 directCall 格；"
                "unknownCause：已知新增错误中二者皆非。分类只表示可能性，不证明因果。"
            ),
            "notCovered": (
                "未解析定义名称、INDIRECT/OFFSET 动态引用、外部工作簿链接、图表页/"
                "宏表或 VBA 包装调用；未验证加载项加载状态；未安装、启用或执行任何"
                "加载项，也未重新运行 Excel 空白副本重算。"
            ),
            "rootScan": (
                "模板根目录递归读取所有非 ~$ 的 .xlsx；登记版本按完整指纹匹配，"
                "其他未登记工作簿只做直接调用扫描，没有空白重算证据，不进入新增错误、"
                "可能上游分类或验收。函数格数按格去重，同一格调用多个不同函数时会"
                "分列统计。"
            ),
        },
        "rootScan": {
            "workbookFiles": len(workbooks),
            "registeredTemplateFiles": len(templates),
            "unregisteredWorkbookFiles": len(unregistered_paths),
            "filesWithDirectCalls": call_versions + unregistered_call_versions,
            "directCallCells": total_calls + unregistered_call_cells,
            "functionCellCounts": _sorted_counts(root_function_counts),
            "registered": {
                "filesWithDirectCalls": call_versions,
                "directCallCells": total_calls,
            },
            "unregistered": {
                "filesWithDirectCalls": unregistered_call_versions,
                "directCallCells": unregistered_call_cells,
                "functionCellCounts": _sorted_counts(unregistered_function_counts),
                "files": unregistered_rows,
            },
        },
        "summary": {
            "catalogVersions": len(catalog),
            "templatesRead": len(templates),
            "directCallVersions": call_versions,
            "directCallCells": total_calls,
            "directCallFunctionCellCounts": _sorted_counts(function_counts),
            "directCallCellsInNewErrors": calls_in_new_errors,
            "newErrorVersions": len(versions),
            "newErrorCells": new_error_cells,
            "newErrorTypes": _sorted_counts(new_error_types),
            "newErrorClassification": {
                "directCall": new_error_classification["directCall"],
                "possibleUpstream": new_error_classification["possibleUpstream"],
                "unknownCause": new_error_classification["unknownCause"],
            },
            "allKnownErrors": {
                "versions": all_known_versions,
                "cells": all_known_cells,
                "classification": {
                    "directCall": all_known_classification["directCall"],
                    "possibleUpstream": all_known_classification["possibleUpstream"],
                    "unknownCause": all_known_classification["unknownCause"],
                },
            },
        },
        "versions": versions,
    }


def _md(value) -> str:
    return str(value).replace("|", "\\|").replace("\n", " ")


def _code(value) -> str:
    safe = _md(value)
    if "`" in safe:
        return f"`` {safe} ``"
    return f"`{safe}`"


def _join_code(values) -> str:
    return "、".join(_code(value) for value in values)


def render_report(evidence: dict) -> str:
    summary = evidence["summary"]
    root_scan = evidence["rootScan"]
    versions = evidence["versions"]
    all_known = summary["allKnownErrors"]
    all_known_classification = all_known["classification"]
    new_classification = summary["newErrorClassification"]
    new_types = "、".join(
        f"{_code(error_type)} {count} 格"
        for error_type, count in summary["newErrorTypes"].items()
    ) or "无"
    lines = [
        "# 底稿模板外接函数只读定位与新增错误复核",
        "",
        f"生成日期：{evidence['generatedOn']}",
        "",
        "> **声明**：本报告只复核空白副本新增的重算错误与外接函数调用的位置。",
        "> 原模板、原版缓存和验收分级均未改变；不得据此签认错误、替代加载项复验或"
        "修改模板公式。",
        "",
        "## 汇总",
        "",
        f"- 已登记科目版本：{summary['catalogVersions']} 份；按完整 SHA-256 校验后实际读取："
        f"{summary['templatesRead']} 份。",
        f"- 模板根目录全部 .xlsx：{root_scan['workbookFiles']} 份；其中有直接调用 "
        f"{root_scan['filesWithDirectCalls']} 份、{root_scan['directCallCells']} 格。"
        f"除登记版本外，未登记工作簿有 {root_scan['unregistered']['filesWithDirectCalls']} "
        f"份、{root_scan['unregistered']['directCallCells']} 格直接调用；这些未登记工作簿"
        "没有空白重算证据，不在本次新增错误或验收范围内。",
        f"- 直接调用 `_xll.*` 的版本：{summary['directCallVersions']} 份；直接调用格："
        f"{summary['directCallCells']} 格。",
        f"- 上述直接调用格落在本次新增错误子集内的："
        f"{summary['directCallCellsInNewErrors']} / {summary['directCallCells']} 格。",
        f"- 新增错误：{summary['newErrorVersions']} 个版本、{summary['newErrorCells']} 格；"
        f"错误类型：{new_types}。",
        f"- 新增错误分类：直接调用 {new_classification['directCall']} 格，"
        f"可能受上游影响 {new_classification['possibleUpstream']} 格，"
        f"原因未明 {new_classification['unknownCause']} 格。",
        "",
        "补充核对：把同一分类器用于全部已知空白重算错误（含原版已有错误），"
        f"共 {all_known['versions']} 个版本、{all_known['cells']} 格，"
        f"得到直接调用 {all_known_classification['directCall']} 格、"
        f"可能受上游影响 {all_known_classification['possibleUpstream']} 格、"
        f"原因未明 {all_known_classification['unknownCause']} 格。"
        f"新增错误子集之外的原版已有错误未被静态引用链归入直接调用类；"
        "这不表示这些错误没有其他成因。",
        "",
        "## 口径与方法",
        "",
        "- " + evidence["method"]["templateMatch"],
        "- " + evidence["method"]["newErrors"],
        "- " + evidence["method"]["formulaRead"],
        "- " + evidence["method"]["classification"],
        "- 未覆盖：" + evidence["method"]["notCovered"],
        "- 根目录补充扫描：" + evidence["method"]["rootScan"],
        "",
        "## 已登记版本：直接调用函数分布",
        "",
    ]
    function_counts = summary["directCallFunctionCellCounts"]
    if function_counts:
        lines.extend(["| 外接函数 | 直接调用格数 |", "| --- | ---: |"])
        for name, count in function_counts.items():
            lines.append(f"| {_code(name)} | {count} |")
        lines.extend(["", "同一格多次调用同一函数仍只计一格。"])
    else:
        lines.append("未发现。")
    lines.extend(
        [
            "",
            "## 模板根目录全量扫描（含未登记工作簿）",
            "",
            f"模板根目录共有 {root_scan['workbookFiles']} 个 .xlsx；登记版本 "
            f"{root_scan['registeredTemplateFiles']} 个、未登记工作簿 "
            f"{root_scan['unregisteredWorkbookFiles']} 个。全目录 "
            f"{root_scan['filesWithDirectCalls']} 个文件共 "
            f"{root_scan['directCallCells']} 个直接调用格；其中登记版本 "
            f"{root_scan['registered']['filesWithDirectCalls']} 个文件/"
            f"{root_scan['registered']['directCallCells']} 格，未登记 "
            f"{root_scan['unregistered']['filesWithDirectCalls']} 个文件/"
            f"{root_scan['unregistered']['directCallCells']} 格。",
            "",
            "未登记工作簿没有空白重算证据，不在本次新增错误、可能上游分类或验收范围内。"
            "函数格数按格去重分别统计，同一格调用多个不同函数时各类别会分别计一次，"
            "因此函数格数合计可大于直接调用格数。",
            "",
        ]
    )
    unregistered_files = root_scan["unregistered"]["files"]
    if unregistered_files:
        lines.extend(
            [
                "| 未登记工作簿（相对路径） | 直接调用格数 | 函数分布（按格去重） |",
                "| --- | ---: | --- |",
            ]
        )
        for row in unregistered_files:
            functions = "、".join(
                f"{_code(name)} {count}"
                for name, count in row["functionCellCounts"].items()
            )
            lines.append(
                f"| {_code(row['relativePath'])} | {row['directCallCells']} | "
                f"{functions} |"
            )
    else:
        lines.append("未发现未登记工作簿的直接调用。")
    lines.extend(
        [
            "",
            "## 按模板汇总",
            "",
            "| 版本 | 模板 | 新增错误 | 错误构成 | 直接调用 | 可能受上游影响 | 原因未明 | 直接调用函数 |",
            "| --- | --- | ---: | --- | ---: | ---: | ---: | --- |",
        ]
    )
    for record in versions:
        error_types = "、".join(
            f"{_code(error_type)} {count}"
            for error_type, count in record["newErrorTypes"].items()
        ) or "无"
        functions = "、".join(
            f"{_code(name)} {count}"
            for name, count in record["directCallFunctionCellCounts"].items()
        ) or "—"
        counts = record["classificationCounts"]
        lines.append(
            f"| {_code(record['templateId'])} | {_md(record['name'])} | "
            f"{record['newErrorCount']} | {error_types} | {counts['directCall']} | "
            f"{counts['possibleUpstream']} | {counts['unknownCause']} | {functions} |"
        )

    direct_rows = [
        (record, entry)
        for record in versions
        for entry in record["newErrors"]
        if entry["category"] == "directCall"
    ]
    upstream_rows = [
        (record, entry)
        for record in versions
        for entry in record["newErrors"]
        if entry["category"] == "possibleUpstream"
    ]
    unknown_rows = [
        (record, entry)
        for record in versions
        for entry in record["newErrors"]
        if entry["category"] == "unknownCause"
    ]

    lines.extend(["", "## 逐格证据：直接调用", ""])
    if direct_rows:
        lines.extend(
            [
                "| 版本 | 模板 | 单元格 | 重算错误 | 外接函数 |",
                "| --- | --- | --- | --- | --- |",
            ]
        )
        for record, entry in direct_rows:
            lines.append(
                f"| {_code(record['templateId'])} | {_md(record['name'])} | "
                f"{_code(entry['sheet'] + '!' + entry['cell'])} | "
                f"{_code(entry['error'])} | {_join_code(entry['functions'])} |"
            )
    else:
        lines.append("无。")

    lines.extend(["", "## 逐格证据：可能受上游影响", ""])
    if upstream_rows:
        lines.extend(
            [
                "| 版本 | 模板 | 单元格 | 重算错误 | 上游直接调用格 |",
                "| --- | --- | --- | --- | --- |",
            ]
        )
        for record, entry in upstream_rows:
            roots = [
                f"{root['sheet']}!{root['cell']}" for root in entry["rootDirectCalls"]
            ]
            lines.append(
                f"| {_code(record['templateId'])} | {_md(record['name'])} | "
                f"{_code(entry['sheet'] + '!' + entry['cell'])} | "
                f"{_code(entry['error'])} | {_join_code(roots)} |"
            )
    else:
        lines.append("无。")

    lines.extend(["", "## 逐格证据：原因未明", ""])
    if unknown_rows:
        lines.extend(
            [
                "| 版本 | 模板 | 单元格 | 重算错误 |",
                "| --- | --- | --- | --- |",
            ]
        )
        for record, entry in unknown_rows:
            lines.append(
                f"| {_code(record['templateId'])} | {_md(record['name'])} | "
                f"{_code(entry['sheet'] + '!' + entry['cell'])} | "
                f"{_code(entry['error'])} |"
            )
    else:
        lines.append("无。")

    lines.extend(
        [
            "",
            "## 未验证事项与边界",
            "",
            "- 加载项来源线索、本机可用性核查与限制见"
            "[外接函数加载项来源与可用性核查](external-function-addin.md)。"
            "加载项是否安装、启用、加载成功及其函数行为均未验证；不能凭函数名认定"
            "加载项缺失。需要时应在获得许可的环境中用对应加载项复算副本。",
            "- 本次没有重新运行后台 Excel 空白副本重算；错误值沿用"
            "[空白副本重算报告](blank-review.md)对应的既有证据。",
            "- 可能受上游影响只表示静态引用链存在，不证明因果；定义名称、"
            "`INDIRECT`/`OFFSET`、外部工作簿链接、图表页/宏表和 VBA 包装调用未解析。",
            "- 未修改原模板，未替换公式，未安装、启用或替换加载项，未硬编码缓存结果，"
            "未改变 `docs/subject-acceptance.md` 的验收分级。",
            "",
            "## 下一步",
            "",
            "1. 先按[外接函数加载项来源与可用性核查](external-function-addin.md)"
            "确认授权环境，再在加载项可用的环境中对原版空白副本重新计算。",
            "2. 优先核对直接调用格，尤其是 HD 销售费用截止测试 A16；再核对"
            "可能受上游影响的查找、求和与跨表衔接格，包括 HJ 的 5 个 `#N/A`。",
            "3. 只有逐格实测与独立审核均通过后，才考虑调整验收状态；在取得加载项复验前，"
            "这 17 份版本继续按受阻处理。",
            "",
            "## 复验与产物",
            "",
            "- 机器可读证据：[external-function-evidence.json](external-function-evidence.json)。",
            "- 重新生成：`python -B scripts/external_function_report.py --write`；"
            "比对产物：`python -B scripts/external_function_report.py --check`。",
            "- 本报告不替代 `subjects --template` 的实时预检、独立审核或逐次交付审核。",
        ]
    )
    return "\n".join(lines) + "\n"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--write", action="store_true", help="写入证据 JSON 与 Markdown 报告")
    group.add_argument("--check", action="store_true", help="与已保存的证据和报告比对")
    args = parser.parse_args(argv)
    try:
        evidence = build_evidence()
        report = render_report(evidence)
        evidence_text = json.dumps(evidence, ensure_ascii=False, indent=2) + "\n"
        if args.write:
            EVIDENCE_PATH.write_text(evidence_text, encoding="utf-8", newline="\n")
            REPORT_PATH.write_text(report, encoding="utf-8", newline="\n")
            print(f"wrote {EVIDENCE_PATH.relative_to(ROOT)} and {REPORT_PATH.relative_to(ROOT)}")
        elif args.check:
            current_evidence = (
                EVIDENCE_PATH.read_text("utf-8") if EVIDENCE_PATH.is_file() else None
            )
            current_report = (
                REPORT_PATH.read_text("utf-8") if REPORT_PATH.is_file() else None
            )
            if current_evidence != evidence_text or current_report != report:
                print(
                    "外接函数证据或报告与当前模板不一致，请运行 --write 重新生成。",
                    file=sys.stderr,
                )
                return 1
            print("external-function evidence and report are up to date")
        else:
            sys.stdout.write(report)
    except (OSError, ValueError, KeyError) as exc:
        print(f"external_function_report: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
