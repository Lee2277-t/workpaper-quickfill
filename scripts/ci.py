#!/usr/bin/env python3
"""Local CI checks for workpaper-quickfill.

Usage:
  python -B scripts/ci.py --quick   # syntax/JSON/CLI/status checks
  python -B scripts/ci.py --full    # quick checks + full unittest + benchmark self-test

This runner is intentionally local: this repository has no remote.  It reports
every command it runs and exits non-zero at the first failure.  Missing external
Excel/Node dependencies are reported by the unittest suite as skipped tests,
never as passes.
"""

from __future__ import annotations

import argparse
import ast
import json
import os
import re
import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]

_LOCAL_PATH_FILES = (
    "docs/practical-workflows.md",
    "docs/template-remediation-checklist.md",
    "docs/maintainer-defect-pack.md",
    "docs/maintainer-defects-evidence.json",
    "workpaper_quickfill/repaired_quote_aliases.json",
    "workpaper_quickfill/repaired_template_aliases.json",
)
_LOCAL_PATH_MARKERS = (
    ("windows-drive", re.compile(r"[A-Za-z]:\\")),
    ("macos-home", re.compile(r"/Users/")),
)


def _python_files() -> list[Path]:
    roots = [ROOT / "workpaper_quickfill", ROOT / "tests", ROOT / "scripts", ROOT / "benchmarks"]
    files: list[Path] = []
    for root in roots:
        if root.is_dir():
            files.extend(sorted(root.rglob("*.py")))
    return files


def check_syntax() -> None:
    files = _python_files()
    for path in files:
        try:
            ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
        except (OSError, UnicodeError, SyntaxError) as exc:
            raise RuntimeError(f"Python 语法/编码检查失败：{path}: {exc}") from exc
    print(f"[ci] syntax ok ({len(files)} files)")


def check_json() -> None:
    patterns = (
        "workpaper_quickfill/*.json",
        "docs/*.json",
        "benchmarks/cases/*/case.json",
        "benchmarks/inputs/*.json",
    )
    files = [path for pattern in patterns for path in sorted(ROOT.glob(pattern))]
    for path in files:
        try:
            json.loads(path.read_text(encoding="utf-8"))
        except (OSError, UnicodeError, json.JSONDecodeError) as exc:
            raise RuntimeError(f"JSON 解析失败：{path}: {exc}") from exc
    print(f"[ci] json ok ({len(files)} files)")


def run_command(label: str, args: list[str]) -> None:
    print(f"[ci] {label}: {' '.join(args)}")
    completed = subprocess.run(args, cwd=ROOT)
    if completed.returncode:
        raise RuntimeError(f"{label} 失败（退出码 {completed.returncode}）")


def check_subjects_cli() -> None:
    print("[ci] subjects CLI smoke")
    completed = subprocess.run(
        [sys.executable, "-B", "quickfill.py", "subjects"],
        cwd=ROOT,
        env={**os.environ, "PYTHONIOENCODING": "utf-8"},
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    if completed.returncode:
        raise RuntimeError(
            f"subjects CLI 失败（退出码 {completed.returncode}）：{completed.stderr.strip()[:500]}"
        )
    try:
        payload = json.loads(completed.stdout)
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"subjects CLI 输出不是 JSON：{exc}") from exc
    if not payload.get("passed") or len(payload.get("templates", [])) != 130:
        raise RuntimeError(
            f"subjects CLI 输出异常：passed={payload.get('passed')!r}, templates={len(payload.get('templates', []))}"
        )
    print("[ci] subjects CLI ok (130 templates)")


def check_no_local_paths() -> None:
    for relative in _LOCAL_PATH_FILES:
        path = ROOT / relative
        try:
            text = path.read_text(encoding="utf-8")
        except (OSError, UnicodeError) as exc:
            raise RuntimeError(f"本地路径检查无法读取 {relative}：{exc}") from exc
        for label, marker in _LOCAL_PATH_MARKERS:
            match = marker.search(text)
            if match:
                raise RuntimeError(
                    f"仓库产物泄漏本地绝对路径：{relative} 命中 {label} "
                    f"（{match.group(0)}）"
                )
    print(f"[ci] no-local-paths ok ({len(_LOCAL_PATH_FILES)} files)")


def quick_checks() -> None:
    check_syntax()
    check_json()
    check_subjects_cli()
    run_command("subject status check", [sys.executable, "-B", "scripts/render_subject_status.py", "check"])
    run_command(
        "remediation checklist check",
        [sys.executable, "-B", "scripts/render_remediation_checklist.py", "check"],
    )
    run_command(
        "maintainer pack check",
        [sys.executable, "-B", "scripts/render_maintainer_pack.py", "check"],
    )
    check_no_local_paths()


def full_checks() -> None:
    quick_checks()
    run_command(
        "unittest",
        [sys.executable, "-B", "-m", "unittest", "discover", "-s", "tests", "-p", "test_*.py", "-v"],
    )
    run_command(
        "benchmark evaluator self-test",
        [sys.executable, "-B", "-m", "benchmarks", "--layer", "selftest"],
    )


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--quick", action="store_true", help="只跑语法、JSON、subjects CLI 与状态清单自检")
    group.add_argument("--full", action="store_true", help="quick + 全量 unittest + 基准 selftest（当前默认）")
    args = parser.parse_args()
    try:
        if args.quick:
            quick_checks()
        else:
            full_checks()
    except RuntimeError as exc:
        print(f"[ci] FAILED: {exc}", file=sys.stderr)
        return 1
    print(f"[ci] {'quick' if args.quick else 'full'} OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
