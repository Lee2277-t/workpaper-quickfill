"""Small subprocess helpers used by the fillers and verifier bridges."""

from __future__ import annotations

import os
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Mapping, Sequence


def publish_staged_file(staged: Path, destination: Path, overwrite: bool) -> None:
    """Publish on the destination volume, refusing even late collisions by default."""
    if overwrite:
        os.replace(staged, destination)
    elif os.name == "nt":
        os.rename(staged, destination)
    else:
        os.link(staged, destination)


@dataclass
class ProcessResult:
    returncode: int
    stdout: str
    stderr: str
    command: list[str]


def run_process(
    command: Sequence[str],
    *,
    cwd: str | Path | None = None,
    env: Mapping[str, str] | None = None,
    timeout: float | None = None,
) -> ProcessResult:
    merged_env = os.environ.copy()
    if env:
        merged_env.update({str(k): str(v) for k, v in env.items()})
    merged_env.setdefault("PYTHONIOENCODING", "utf-8")
    proc = subprocess.run(
        [str(item) for item in command],
        cwd=str(cwd) if cwd is not None else None,
        env=merged_env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
    )
    return ProcessResult(
        returncode=proc.returncode,
        stdout=proc.stdout or "",
        stderr=proc.stderr or "",
        command=[str(item) for item in command],
    )


def parse_year_args(values: Sequence[str] | None) -> list[int]:
    years: list[int] = []
    for raw in values or ():
        for part in str(raw).replace("，", ",").split(","):
            part = part.strip()
            if not part:
                continue
            try:
                year = int(part)
            except ValueError as exc:
                raise ValueError(f"无效的年份：{part!r}") from exc
            if year not in years:
                years.append(year)
    return years
