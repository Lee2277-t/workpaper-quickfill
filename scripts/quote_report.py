"""Render a read-only diagnosis report for curly-quote formula defects.

The caller supplies evidence from an original blank-copy workbook recalculated
by backend Excel.  Known curly-quote locations must reproduce exactly
``#NAME?`` at the same address, with no extra errors, to count as a complete
match.  This module only formats validated evidence; it does not inspect or
change templates.
"""

import json
import re
import sys


_EXPECTED_ERROR = "#NAME?"
_EXCEL_ERRORS = frozenset(
    {
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#SPILL!",
        "#CALC!",
        "#FIELD!",
        "#BLOCKED!",
        "#UNKNOWN!",
        "#CONNECT!",
        "#BUSY!",
        "#PYTHON!",
        "#GETTING_DATA",
    }
)
_REQUIRED_FIELDS = ("templateId", "name", "locations", "errors")
_TEMPLATE_ID = re.compile(r"[0-9a-f]{12}\Z")
_CELL = re.compile(r"\$?([A-Z]{1,3})\$?([1-9][0-9]*)\Z")
_MAX_COLUMN = 16384
_MAX_ROW = 1048576


def _text(value, label):
    if not isinstance(value, str) or not value or value != value.strip():
        raise ValueError(
            f"{label} must be a non-empty string without outer whitespace"
        )
    if any(ord(character) < 32 or ord(character) == 127 for character in value):
        raise ValueError(f"{label} must not contain control characters")
    return value


def _cell_ref(value, label):
    if not isinstance(value, str):
        raise ValueError(f"{label} must be a string")
    if not value or value != value.strip():
        raise ValueError(f"{label} must be a non-empty address without outer whitespace")
    if any(ord(character) < 32 or ord(character) == 127 for character in value):
        raise ValueError(f"{label} must not contain control characters")
    if value.count("!") != 1:
        raise ValueError(f"{label} must have the form Sheet!A1")
    sheet, coordinate = value.split("!", 1)
    if not sheet.strip():
        raise ValueError(f"{label} has an invalid sheet name")
    match = _CELL.fullmatch(coordinate)
    if match is None:
        raise ValueError(f"{label} has an invalid cell coordinate")
    letters, row_text = match.groups()
    column = 0
    for letter in letters:
        column = column * 26 + ord(letter) - 64
    row = int(row_text)
    if column > _MAX_COLUMN or row > _MAX_ROW:
        raise ValueError(f"{label} is outside Excel worksheet bounds")
    return f"{sheet}!{letters}{row}"


def _validated(rows):
    if not isinstance(rows, list) or not rows:
        raise ValueError("rows must be a non-empty list")

    records = []
    seen_ids = set()
    for index, row in enumerate(rows):
        label = f"rows[{index}]"
        if not isinstance(row, dict):
            raise ValueError(f"{label} must be a dict")
        missing = [field for field in _REQUIRED_FIELDS if field not in row]
        if missing:
            raise ValueError(
                f"{label} is missing required fields: {', '.join(missing)}"
            )
        extra = [field for field in row if field not in _REQUIRED_FIELDS]
        if extra:
            raise ValueError(
                f"{label} has unknown fields: {', '.join(map(str, extra))}"
            )

        template_id = row["templateId"]
        if not isinstance(template_id, str) or _TEMPLATE_ID.fullmatch(template_id) is None:
            raise ValueError(
                f"{label}.templateId must be 12 lowercase hexadecimal characters"
            )
        if template_id in seen_ids:
            raise ValueError(f"duplicate templateId: {template_id}")
        seen_ids.add(template_id)

        name = _text(row["name"], f"{label}.name")

        location_values = row["locations"]
        if not isinstance(location_values, list) or not location_values:
            raise ValueError(f"{label}.locations must be a non-empty list")
        targets = []
        target_keys = set()
        for location_index, location in enumerate(location_values):
            canonical = _cell_ref(
                location, f"{label}.locations[{location_index}]"
            )
            if canonical in target_keys:
                raise ValueError(
                    f"{label}.locations contains duplicate cell: {location}"
                )
            target_keys.add(canonical)
            targets.append((location, canonical))

        error_values = row["errors"]
        if not isinstance(error_values, dict):
            raise ValueError(f"{label}.errors must be a dict")
        errors = {}
        for address, error_type in error_values.items():
            canonical = _cell_ref(address, f"{label}.errors address")
            if canonical in errors:
                raise ValueError(f"{label}.errors contains duplicate cell: {address}")
            if not isinstance(error_type, str) or error_type not in _EXCEL_ERRORS:
                raise ValueError(
                    f"{label}.errors[{address!r}] is not a valid Excel error"
                )
            errors[canonical] = (address, error_type)

        hits = 0
        unmatched = []
        for location, canonical in targets:
            actual = errors.get(canonical)
            if actual is None:
                unmatched.append(f"{location}（期望 {_EXPECTED_ERROR}，未报错）")
            elif actual[1] != _EXPECTED_ERROR:
                unmatched.append(
                    f"{location}（期望 {_EXPECTED_ERROR}，实际 {actual[1]}）"
                )
            else:
                hits += 1

        extra_errors = sorted(
            (
                (address, error_type)
                for canonical, (address, error_type) in errors.items()
                if canonical not in target_keys
            ),
            key=lambda item: item[0],
        )

        if hits == len(targets) and not extra_errors:
            diagnosis = "完全吻合"
        elif hits == 0:
            diagnosis = "不完全吻合（未复现任何目标错误）"
        elif hits == len(targets):
            diagnosis = "不完全吻合（目标格均命中，但有额外错误）"
        else:
            diagnosis = "不完全吻合（部分目标未复现）"

        records.append(
            {
                "templateId": template_id,
                "name": name,
                "targets": [location for location, _ in targets],
                "hits": hits,
                "unmatched": unmatched,
                "extra": [
                    f"{address}（{error_type}）"
                    for address, error_type in extra_errors
                ],
                "diagnosis": diagnosis,
            }
        )
    return records


def _markdown_cell(value):
    return value.replace("|", "\\|")


def render_report(rows):
    """Return a Chinese Markdown report for validated blank-copy evidence."""
    records = _validated(rows)
    total_templates = len(records)
    total_targets = sum(len(record["targets"]) for record in records)
    total_hits = sum(record["hits"] for record in records)
    complete_templates = sum(
        record["diagnosis"] == "完全吻合" for record in records
    )

    lines = [
        "# 底稿模板引号缺陷只读诊断报告",
        "",
        "> **声明**：本报告仅限空白副本诊断，不能据此放行或交付；"
        "原模板不变，不得擅改风险评级或模板。",
        "",
        "证据口径：`locations` 为已知弯引号位置，`errors` 为该原版空白副本经"
        "后台 Excel 重新计算后的全部错误；每个目标格须原址复现 `#NAME?`，"
        "同址异类、缺报、错位和额外错误均不计为完全吻合。",
        "",
        "## 汇总",
        "",
        f"- 模板数：{total_templates}",
        f"- 目标总数：{total_targets}",
        f"- 命中格数：{total_hits}",
        f"- 完全吻合模板数：{complete_templates}",
        "",
        "## 模板明细",
        "",
        "| 版本 | 名称 | 原目标位置 | 复现的目标格数 | 未匹配 | 额外错误 | 诊断结论 |",
        "| --- | --- | --- | ---: | --- | --- | --- |",
    ]

    for record in records:
        target_text = "<br>".join(
            _markdown_cell(target) for target in record["targets"]
        )
        unmatched_text = "<br>".join(
            _markdown_cell(item) for item in record["unmatched"]
        ) or "—"
        extra_text = "<br>".join(
            _markdown_cell(item) for item in record["extra"]
        ) or "—"
        lines.append(
            f"| {record['templateId']} | {_markdown_cell(record['name'])} | "
            f"{target_text} | {record['hits']} | {unmatched_text} | "
            f"{extra_text} | {record['diagnosis']} |"
        )

    lines.append("")
    return "\n".join(lines)


def _unique_object(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError(f"duplicate JSON object key: {key}")
        result[key] = value
    return result


def main(argv=None):
    arguments = sys.argv[1:] if argv is None else argv
    if len(arguments) != 1:
        print(
            "usage: python -B scripts/quote_report.py INPUT.json",
            file=sys.stderr,
        )
        return 2
    try:
        with open(arguments[0], "r", encoding="utf-8-sig") as handle:
            rows = json.load(handle, object_pairs_hook=_unique_object)
        report = render_report(rows)
    except (OSError, ValueError) as exc:
        print(f"quote_report: {exc}", file=sys.stderr)
        return 1
    output = report.encode("utf-8")
    if hasattr(sys.stdout, "buffer"):
        sys.stdout.buffer.write(output)
    else:
        sys.stdout.write(report)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
