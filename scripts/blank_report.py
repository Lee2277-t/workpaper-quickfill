#!/usr/bin/env python3
"""Render a read-only diagnosis of recalculated blank template copies.

The caller supplies ``{template_sha256: {sheet!cell: excel_error}}``.  An empty
mapping means "recalculated, no errors"; a missing key means "not recalculated".
Only recalculated templates are rendered in detail.
"""

from __future__ import annotations

import json
import re
import sys
from collections import Counter
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
ERRORS_PATH = ROOT / "workpaper_quickfill" / "blank_errors.json"
CATALOG_PATH = ROOT / "workpaper_quickfill" / "subject_layouts.json"


def _natural_key(value):
    return tuple(
        int(part) if part.isdigit() else part
        for part in re.split(r"(\d+)", value)
    )


def render_report(errors, catalog):
    """Return Chinese Markdown for the recalculated blank-copy evidence."""
    if not isinstance(errors, dict) or not errors:
        raise ValueError("errors must be a non-empty dict")
    if not isinstance(catalog, dict) or not catalog:
        raise ValueError("catalog must be a non-empty dict")

    unknown = sorted(key for key in errors if key not in catalog)
    if unknown:
        raise ValueError(f"unknown template hash: {', '.join(unknown)}")

    records = []
    templates_by_error = Counter()
    cells_by_error = Counter()
    total_errors = sum(len(mapping) for mapping in errors.values())

    for key, cell_errors in errors.items():
        item = catalog[key]
        groups = {}
        for address, error_type in cell_errors.items():
            sheet, _cell = address.rsplit("!", 1)
            groups.setdefault((sheet, error_type), []).append(address)
        for error_type in set(cell_errors.values()):
            templates_by_error[error_type] += 1
        cells_by_error.update(cell_errors.values())

        record_groups = []
        for (sheet, error_type), addresses in sorted(groups.items()):
            addresses.sort(
                key=lambda address: _natural_key(address.rsplit("!", 1)[1])
            )
            record_groups.append((sheet, error_type, addresses))
        records.append(
            {
                "key": key,
                "id": key[:12],
                "code": item["code"],
                "name": item["name"],
                "groups": record_groups,
            }
        )

    records.sort(key=lambda record: (record["code"], record["name"], record["key"]))
    zero_records = [record for record in records if not record["groups"]]
    untested = len(catalog) - len(errors)

    lines = [
        "# 底稿模板空白副本重算错误诊断",
        "",
        "> **声明**：本报告仅限原版空白副本的后台 Excel 实测提示；"
        "原版空白副本与实填底稿不同，**不能据此放行或交付**，"
        "严禁擅改公式或代填风险评级，也不改变模板验收等级。",
        "",
        "证据口径：`workpaper_quickfill/blank_errors.json` 中，"
        "**空字典表示已复算且无错误，缺少键表示未复算**，两者不可混淆；"
        "本报告只列已复算版本的明细。表名以「」原样引用，保留首尾空格和名称中的感叹号。",
        "",
        "## 汇总",
        "",
        f"- 总模板数：{len(catalog)}（模板目录口径）",
        f"- 已复算：{len(errors)}",
        f"- 未复算：{untested}（无结论，不算零错，不展示明细）",
        f"- 零错模板数：{len(zero_records)}",
        f"- 有错模板数：{len(records) - len(zero_records)}",
        f"- 错误格总数：{total_errors}",
        "",
        "## 错误类型汇总",
        "",
    ]

    if cells_by_error:
        lines.extend(
            [
                "| 错误类型 | 涉及模板数 | 错误格数 |",
                "| --- | ---: | ---: |",
            ]
        )
        for error_type in sorted(
            cells_by_error,
            key=lambda value: (-cells_by_error[value], value),
        ):
            lines.append(
                f"| `{error_type}` | {templates_by_error[error_type]} | "
                f"{cells_by_error[error_type]} |"
            )
    else:
        lines.append("（无错误类型）")

    lines.extend(["", "## 有错模板", ""])
    if len(records) == len(zero_records):
        lines.append("无。")
    for record in records:
        if not record["groups"]:
            continue
        lines.extend(
            [
                f"### `{record['id']}` {record['code']} {record['name']}",
                "",
            ]
        )
        for sheet, error_type, addresses in record["groups"]:
            address_text = "、".join(f"`{address}`" for address in addresses)
            lines.append(
                f"- 表名：「{sheet}」；错误类型：`{error_type}`；"
                f"格数：{len(addresses)}；地址：{address_text}"
            )
        lines.append("")

    lines.extend(["## 零错模板", ""])
    if zero_records:
        for record in zero_records:
            lines.append(
                f"- `{record['id']}` {record['code']} {record['name']}："
                "已复算，0 个 Excel 错误。"
            )
    else:
        lines.append("无。")
    return "\n".join(lines) + "\n"


def main():
    """Read the two JSON files from the repository and print UTF-8 Markdown."""
    try:
        errors = json.loads(ERRORS_PATH.read_text("utf-8"))
        catalog = json.loads(CATALOG_PATH.read_text("utf-8"))
        report = render_report(errors, catalog)
    except (OSError, ValueError) as exc:
        print(f"blank_report: {exc}", file=sys.stderr)
        return 1

    output = report.encode("utf-8")
    if hasattr(sys.stdout, "buffer"):
        sys.stdout.buffer.write(output)
    else:
        sys.stdout.write(report)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
