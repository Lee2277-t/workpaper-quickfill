"""Deterministic post-fill checks for generated .docx files.

The scanner works on the OOXML zip directly (no Word/WPS COM) so it can be
used on machines without Office. It reads visible text from the document,
headers, footers, footnotes, endnotes and comments.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any, Iterable, Sequence

from lxml import etree


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
_PART_RE = re.compile(
    r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$"
)
DEFAULT_PLACEHOLDER_PATTERNS = (r"\{\{[^{}\r\n]{1,200}\}\}",)
_MAX_HITS = 200


def compile_patterns(patterns: Iterable[str]) -> list[re.Pattern[str]]:
    compiled: list[re.Pattern[str]] = []
    for raw in patterns:
        text = str(raw)
        if not text:
            continue
        try:
            compiled.append(re.compile(text))
        except re.error as exc:
            raise ValueError(f"无效的占位符正则：{text!r}：{exc}") from exc
    return compiled


def _part_sort_key(name: str) -> tuple[int, str]:
    order = {
        "document": 0,
        "header": 1,
        "footer": 2,
        "footnotes": 3,
        "endnotes": 4,
        "comments": 5,
    }
    stem = re.sub(r"\d+$", "", Path(name).stem)
    return (order.get(stem, 9), name)


def _run_highlight(run: etree._Element) -> str | None:
    rpr = run.find(f"{W}rPr")
    if rpr is None:
        return None
    highlight = rpr.find(f"{W}highlight")
    if highlight is not None:
        value = (highlight.get(f"{W}val") or "").strip()
        # Upstream word-batch-generator only treats yellow highlights as
        # fill slots. Other highlight colours may be intentional emphasis
        # and must not create false failures in the post-fill gate.
        if value.lower() == "yellow":
            return value
    return None


def _context(text: str, start: int, end: int, radius: int = 35) -> str:
    left = max(0, start - radius)
    right = min(len(text), end + radius)
    value = text[left:right].replace("\r", " ").replace("\n", " ")
    return value.strip()


def _part_visible_text(root: etree._Element) -> str:
    """Collect visible <w:t> text, separating distinct <w:p> paragraphs with '\\n'.

    Runs inside the same paragraph stay directly concatenated so split placeholders
    (e.g. '{{' + 'company' + '}}') still match, while adjacent paragraphs/table cells
    do not glue digits together and hide stale years (e.g. '100.00' + '2024年度').
    """
    chunks: list[str] = []
    t_tag = f"{W}t"
    p_tag = f"{W}p"

    def visit(el: etree._Element) -> None:
        tag = el.tag
        if tag == t_tag:
            if el.text:
                chunks.append(el.text)
            return
        if tag == p_tag:
            if chunks and chunks[-1] != "\n":
                chunks.append("\n")
            for child in el:
                visit(child)
            if chunks and chunks[-1] != "\n":
                chunks.append("\n")
            return
        for child in el:
            visit(child)

    visit(root)
    return "".join(chunks).strip("\n")


def scan_docx(
    path: str | Path,
    *,
    placeholder_patterns: Sequence[re.Pattern[str]] = (),
    stale_years: Sequence[int] = (),
    include_paragraphs: bool = False,
) -> dict[str, Any]:
    """Scan one .docx and return visible-text-based checks."""

    file_path = Path(path)
    result: dict[str, Any] = {
        "path": str(file_path),
        "readable": False,
        "parts": [],
        "flatText": "",
        "placeholders": [],
        "highlights": [],
        "staleYears": [],
    }
    if file_path.suffix.lower() != ".docx":
        result["error"] = f"只支持 .docx（收到 {file_path.suffix or '无扩展名'}）"
        return result
    if not file_path.is_file():
        result["error"] = "文件不存在"
        return result

    try:
        with zipfile.ZipFile(file_path, "r") as archive:
            names = archive.namelist()
            parts = sorted(
                (name for name in names if _PART_RE.match(name)),
                key=_part_sort_key,
            )
            parser = etree.XMLParser(resolve_entities=False, no_network=True)
            all_text: list[str] = []
            for part_name in parts:
                root = etree.fromstring(archive.read(part_name), parser=parser)
                # Collect only Word text nodes; itertext() also picks up XML
                # markup text and field instructions that are not visible.
                if include_paragraphs:
                    paragraphs = result.setdefault("paragraphs", [])
                    for paragraph in root.iter(f"{W}p"):
                        paragraphs.append("".join(t.text or "" for t in paragraph.iter(f"{W}t")))
                part_visible = _part_visible_text(root)
                all_text.append(part_visible)
                result["parts"].append(
                    {
                        "part": part_name,
                        "textLength": len(part_visible),
                    }
                )

                for run in root.iter(f"{W}r"):
                    run_text = "".join(
                        (node.text or "") for node in run.iter(f"{W}t")
                    )
                    if not run_text.strip():
                        continue
                    highlight = _run_highlight(run)
                    if highlight:
                        if len(result["highlights"]) < _MAX_HITS:
                            result["highlights"].append(
                                {
                                    "part": part_name,
                                    "value": highlight,
                                    "text": run_text[:300],
                                }
                            )
                        result.setdefault("_highlightCount", 0)
                        result["_highlightCount"] += 1
                # Placeholder matching must see text split across runs.
                for pattern in placeholder_patterns:
                    for match in pattern.finditer(part_visible):
                        if len(result["placeholders"]) < _MAX_HITS:
                            result["placeholders"].append(
                                {
                                    "part": part_name,
                                    "match": match.group(0)[:300],
                                    "context": _context(
                                        part_visible, match.start(), match.end()
                                    ),
                                }
                            )
                        result.setdefault("_placeholderCount", 0)
                        result["_placeholderCount"] += 1
                for year in stale_years:
                    for match in re.finditer(rf"(?<!\d){int(year)}(?!\d)", part_visible):
                        if len(result["staleYears"]) < _MAX_HITS:
                            result["staleYears"].append(
                                {
                                    "part": part_name,
                                    "year": int(year),
                                    "context": _context(
                                        part_visible, match.start(), match.end()
                                    ),
                                }
                            )
                        result.setdefault("_staleYearCount", 0)
                        result["_staleYearCount"] += 1
    except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError, OSError) as exc:
        result["error"] = f"无法读取 Word 文件：{exc}"
        return result

    result["readable"] = True
    result["flatText"] = "\u0000".join(all_text)
    result["highlightCount"] = result.get("_highlightCount", 0)
    result["placeholderCount"] = result.get("_placeholderCount", 0)
    result["staleYearCount"] = result.get("_staleYearCount", 0)
    for key in ("_highlightCount", "_placeholderCount", "_staleYearCount"):
        result.pop(key, None)
    return result


def _add_failure(
    failures: list[dict[str, Any]],
    file_path: str,
    kind: str,
    message: str,
    **extra: Any,
) -> None:
    item = {"type": kind, "file": file_path, "message": message}
    item.update(extra)
    failures.append(item)


def verify_word_outputs(
    template: str | Path,
    outputs: Sequence[str | Path],
    *,
    stale_years: Sequence[int] = (),
    placeholder_patterns: Sequence[str] = DEFAULT_PLACEHOLDER_PATTERNS,
    check_highlights: bool = True,
    forbidden_terms: Sequence[str] = (),
    expected_count: int | None = None,
    allow_unchanged: bool = False,
    expected_text: dict[Path, dict[str, str] | set[str]] | None = None,
) -> dict[str, Any]:
    """Check generated Word files against the template and common leftovers."""

    template_path = Path(template)
    pattern_objects = compile_patterns(placeholder_patterns)
    template_scan = scan_docx(
        template_path,
        placeholder_patterns=pattern_objects,
        stale_years=stale_years,
    )
    failures: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    files: list[dict[str, Any]] = []
    output_paths = [Path(item) for item in outputs]
    forbidden_terms = [str(term) for term in forbidden_terms if str(term)]

    if not output_paths:
        _add_failure(
            failures,
            "",
            "word_no_outputs",
            "没有可验收的生成文件。",
        )
    if expected_count is not None and len(output_paths) != int(expected_count):
        _add_failure(
            failures,
            "",
            "word_output_count_mismatch",
            f"生成文件数为 {len(output_paths)}，期望 {expected_count}。",
            actualCount=len(output_paths),
            expectedCount=int(expected_count),
        )
    if not template_scan.get("readable"):
        warnings.append(
            {
                "type": "word_template_unreadable",
                "message": template_scan.get("error") or "模板无法读取，无法比较内容变化。",
            }
        )
    if not pattern_objects:
        warnings.append(
            {
                "type": "word_placeholder_check_disabled",
                "message": "未启用占位符正则检查。",
            }
        )
    if not stale_years:
        warnings.append(
            {
                "type": "word_stale_year_check_disabled",
                "message": "未提供 --stale-year，跳过硬编码旧年份检查。",
            }
        )

    for output_path in output_paths:
        scan = scan_docx(
            output_path,
            include_paragraphs=bool(expected_text and isinstance(expected_text.get(output_path), set)),
            placeholder_patterns=pattern_objects,
            stale_years=stale_years,
        )
        file_result: dict[str, Any] = {
            "path": str(output_path),
            "passed": True,
            "readable": bool(scan.get("readable")),
            "placeholders": scan.get("placeholders", []),
            "placeholderCount": int(scan.get("placeholderCount", 0)),
            "highlights": scan.get("highlights", []),
            "highlightCount": int(scan.get("highlightCount", 0)),
            "staleYears": scan.get("staleYears", []),
            "staleYearCount": int(scan.get("staleYearCount", 0)),
            "forbiddenTermCounts": {},
            "flatText": scan.get("flatText", ""),
        }
        if not scan.get("readable"):
            _add_failure(
                failures,
                str(output_path),
                "word_file_unreadable",
                scan.get("error") or "生成文件无法读取。",
            )
            file_result["passed"] = False
            files.append(file_result)
            continue

        if expected_text:
            expected = expected_text.get(output_path)
            actual = scan["flatText"]
            if isinstance(expected, dict):
                anchors = sorted(expected, key=len, reverse=True)
                pattern = "|".join(re.escape(anchor) for anchor in anchors)
                wanted = re.sub(pattern, lambda m: expected[m.group()], template_scan["flatText"])
                matches = actual == wanted
                file_result["sourceCheck"] = "fullText"
            else:
                actual = "\n".join(scan.get("paragraphs", []))
                matches = bool(expected) and all(
                    re.search(r"(?<![0-9.,])" + re.escape(value) + r"(?![0-9.,])", actual)
                    if re.fullmatch(r"[+-]?[0-9.,]+", value) else value in actual
                    for value in expected or ()
                )
                file_result["sourceCheck"] = "valuePresence"
            if not matches:
                _add_failure(failures, str(output_path), "word_source_mismatch",
                             "生成内容与清单预期不符，请复核字段及一对多明细。")
                file_result["passed"] = False

        if scan.get("placeholderCount", 0):
            sample = scan["placeholders"][0]
            _add_failure(
                failures,
                str(output_path),
                "word_placeholder_left",
                f"生成文件仍含占位符：{sample.get('match', '')}",
                count=scan["placeholderCount"],
                part=sample.get("part"),
            )
            file_result["passed"] = False
        if check_highlights and scan.get("highlightCount", 0):
            sample = scan["highlights"][0]
            _add_failure(
                failures,
                str(output_path),
                "word_highlight_left",
                f"生成文件仍含高亮文本（可能未替换）：{sample.get('text', '')}",
                count=scan["highlightCount"],
                part=sample.get("part"),
                highlight=sample.get("value"),
            )
            file_result["passed"] = False
        if scan.get("staleYearCount", 0):
            sample = scan["staleYears"][0]
            _add_failure(
                failures,
                str(output_path),
                "word_stale_year",
                f"生成文件含待拦截旧年份 {sample.get('year')}：{sample.get('context', '')}",
                count=scan["staleYearCount"],
                part=sample.get("part"),
            )
            file_result["passed"] = False
        for term in forbidden_terms:
            text = scan.get("flatText", "")
            count = text.count(term)
            if count:
                index = text.find(term)
                _add_failure(
                    failures,
                    str(output_path),
                    "word_forbidden_term_left",
                    f"生成文件仍含模板示例文字「{term}」："
                    f"{_context(text, index, index + len(term))}",
                    term=term,
                    count=count,
                )
                file_result["forbiddenTermCounts"][term] = count
                file_result["passed"] = False
        if (
            not allow_unchanged
            and template_scan.get("readable")
            and scan.get("flatText") == template_scan.get("flatText")
        ):
            _add_failure(
                failures,
                str(output_path),
                "word_output_unchanged",
                "生成文件正文与模板完全一致，可能没有发生任何替换。",
            )
            file_result["passed"] = False
        file_result.pop("flatText", None)
        files.append(file_result)

    checks = {
        "placeholders": {
            "checked": bool(pattern_objects),
            "passed": not any(f["type"] == "word_placeholder_left" for f in failures),
            "hitCount": sum(item["placeholderCount"] for item in files),
        },
        "highlights": {
            "checked": bool(check_highlights),
            "passed": not any(f["type"] == "word_highlight_left" for f in failures),
            "hitCount": sum(item["highlightCount"] for item in files),
        },
        "staleYears": {
            "checked": bool(stale_years),
            "passed": not any(f["type"] == "word_stale_year" for f in failures),
            "years": [int(year) for year in stale_years],
            "hitCount": sum(item["staleYearCount"] for item in files),
        },
        "outputCount": {
            "checked": expected_count is not None,
            "passed": not any(
                f["type"] == "word_output_count_mismatch" for f in failures
            ),
            "actual": len(output_paths),
            "expected": expected_count,
        },
        "forbiddenTerms": {
            "checked": bool(forbidden_terms),
            "terms": forbidden_terms,
            "passed": not any(
                f["type"] == "word_forbidden_term_left" for f in failures
            ),
        },
    }
    return {
        "checked": True,
        "passed": not failures,
        "template": str(template_path),
        "fileCount": len(output_paths),
        "checks": checks,
        "files": files,
        "failures": failures,
        "warnings": warnings,
    }
