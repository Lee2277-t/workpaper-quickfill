"""Opt-in bridge to the workpaper-verifier Excel COM daemon.

This module is intentionally lightweight: it is imported only by the heavy
Excel fill paths and by the ``excel-daemon`` subcommand.  It must never be
imported from the lazy ``subjects --compact`` path.
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from typing import Any, Callable, Sequence

from .runner import run_process


_TRUTHY = {"1", "true", "yes", "on"}
_DAEMON_ACTIONS = ("start", "stop", "status", "ping")


def is_daemon_enabled(flag: bool | None = False) -> bool:
    """Return True when the CLI flag or the opt-in environment enables it."""

    if flag is True:
        return True
    return os.environ.get("WORKPAPER_EXCEL_DAEMON", "").strip().lower() in _TRUTHY


def discover_daemon_client(batch_or_audit_path: Path) -> Path | None:
    """Find ``excel_daemon_client.py`` beside the verifier tools."""

    path = Path(batch_or_audit_path).expanduser()
    directory = path if path.is_dir() else path.parent
    client = directory / "excel_daemon_client.py"
    return client if client.is_file() else None


def _oneshot_fill_command(
    manifest_path: Path,
    batch_path: Path,
    powershell: str,
) -> list[str]:
    return [
        str(powershell),
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(batch_path),
        "-Action",
        "fill-batch",
        "-ManifestPath",
        str(manifest_path),
    ]


def _daemon_fill_command(
    manifest_path: Path,
    client_path: Path,
    powershell: str,
) -> list[str]:
    command = [
        sys.executable,
        "-B",
        str(client_path),
        "fill-batch",
        "--manifest",
        str(manifest_path),
        "--auto-start",
        "--powershell",
        str(powershell),
    ]
    raw_timeout = os.environ.get(
        "WORKPAPER_EXCEL_DAEMON_IDLE_TIMEOUT", ""
    ).strip()
    if raw_timeout:
        try:
            idle_timeout = int(raw_timeout)
        except ValueError:
            idle_timeout = None
        if idle_timeout is not None and idle_timeout > 0:
            command.extend(["--idle-timeout", str(idle_timeout)])
    pipe_name = os.environ.get("WORKPAPER_EXCEL_DAEMON_PIPE", "").strip()
    if pipe_name:
        command.extend(["--pipe-name", pipe_name])
    return command


def _parse_json_payload(stdout: str) -> dict[str, Any] | None:
    raw = (stdout or "").lstrip("\ufeff").strip()
    if not raw:
        return None
    candidates = [raw]
    start = raw.find("{")
    end = raw.rfind("}")
    if start != -1 and end > start:
        candidates.append(raw[start : end + 1])
    for candidate in candidates:
        try:
            payload = json.loads(candidate)
        except Exception:
            continue
        if isinstance(payload, dict):
            return payload
    return None


def _has_valid_results(payload: dict[str, Any]) -> bool:
    results = payload.get("results")
    return isinstance(results, list) and all(
        isinstance(item, dict) for item in results
    )


def run_excel_batch_command(
    *,
    manifest_path: Path,
    batch_path: Path,
    powershell: str,
    excel_daemon: bool,
    run_process_fn: Callable[[Sequence[str]], Any],
    warnings: list[dict[str, Any]] | None = None,
    on_engine_mode: Callable[[str], None] | None = None,
) -> tuple[list[str], Any, dict[str, Any]]:
    """Run one Excel fill batch, optionally through the COM daemon.

    Exit code 1 from the daemon is a normal completed workbook with formula
    errors and is *never* retried.  Exit code 2, a transport/JSON failure or
    a missing client transparently falls back to the one-shot PowerShell path.
    """

    fallback_command = _oneshot_fill_command(
        manifest_path, batch_path, powershell
    )

    def fallback(message: str) -> tuple[list[str], Any, dict[str, Any]]:
        if warnings is not None:
            warnings.append(
                {"type": "excel_daemon_fallback", "message": message}
            )
        if on_engine_mode is not None:
            on_engine_mode("oneshot")
        proc = run_process_fn(fallback_command)
        return fallback_command, proc, {"engineMode": "oneshot"}

    if not is_daemon_enabled(excel_daemon):
        proc = run_process_fn(fallback_command)
        if on_engine_mode is not None:
            on_engine_mode("oneshot")
        return fallback_command, proc, {"engineMode": "oneshot"}

    client_path = discover_daemon_client(batch_path)
    if client_path is None:
        return fallback(
            "未找到 excel_daemon_client.py，已自动回退到一次性 excel_batch.ps1。"
        )

    daemon_command = _daemon_fill_command(
        manifest_path, client_path, powershell
    )
    try:
        proc = run_process_fn(daemon_command)
    except Exception as exc:
        return fallback(
            "Excel COM 守护进程调用失败"
            f"（{type(exc).__name__}），已自动回退到一次性 excel_batch.ps1。"
        )

    payload = _parse_json_payload(getattr(proc, "stdout", ""))
    if (
        proc.returncode in (0, 1)
        and isinstance(payload, dict)
        and _has_valid_results(payload)
    ):
        meta: dict[str, Any] = {"engineMode": "daemon"}
        for key in ("daemonPid", "excelPid"):
            if key in payload:
                meta[key] = payload[key]
        if on_engine_mode is not None:
            on_engine_mode("daemon")
        return daemon_command, proc, meta

    if proc.returncode == 2:
        return fallback(
            "Excel COM 守护进程不可用（退出码 2），"
            "已自动回退到一次性 excel_batch.ps1。"
        )
    return fallback(
        "Excel COM 守护进程未返回有效结果"
        f"（退出码 {getattr(proc, 'returncode', '?')}），"
        "已自动回退到一次性 excel_batch.ps1。"
    )


def _daemon_failure(
    action: str,
    message: str,
    *,
    exit_code: int = 2,
) -> dict[str, Any]:
    return {
        "command": "excel-daemon",
        "action": action,
        "ok": False,
        "passed": False,
        "exitCode": exit_code,
        "failure": {
            "type": "excel_daemon_unavailable",
            "message": message,
        },
    }


def manage_excel_daemon(
    *,
    action: str,
    verifier: str | Path | None = None,
    idle_timeout: int | None = None,
    pipe_name: str | None = None,
    run_process_fn: Callable[[Sequence[str]], Any] | None = None,
) -> dict[str, Any]:
    """Start, stop, inspect or ping the verifier's Excel COM daemon."""

    action = str(action)
    if action not in _DAEMON_ACTIONS:
        return _daemon_failure(
            action, f"不支持的 excel-daemon 动作：{action or '空'}。"
        )
    if os.name != "nt":
        return _daemon_failure(
            action, "Excel COM 守护进程仅支持 Windows。"
        )
    try:
        from .excel_common import _discover_tools

        _xlsx_fast, audit_verify = _discover_tools(verifier)
    except Exception as exc:
        message = getattr(exc, "message", None)
        if not isinstance(message, str) or not message:
            message = f"找不到 workpaper-verifier 工具：{type(exc).__name__}。"
        return _daemon_failure(action, message)

    client_path = discover_daemon_client(audit_verify)
    if client_path is None:
        return _daemon_failure(
            action,
            "未找到 excel_daemon_client.py；请确认 workpaper-verifier 已包含守护进程客户端。",
        )

    command = [sys.executable, "-B", str(client_path), action]
    if action == "start" and idle_timeout is not None:
        command.extend(["--idle-timeout", str(idle_timeout)])
    if pipe_name:
        command.extend(["--pipe-name", str(pipe_name)])

    runner = run_process_fn or run_process
    try:
        proc = runner(command)
    except Exception as exc:
        return _daemon_failure(
            action,
            f"调用 excel_daemon_client.py 失败：{type(exc).__name__}。",
        )

    payload = _parse_json_payload(getattr(proc, "stdout", ""))
    if not isinstance(payload, dict):
        return _daemon_failure(
            action,
            "excel_daemon_client.py 未返回可解析的 JSON"
            f"（退出码 {getattr(proc, 'returncode', '?')}）。",
        )

    returncode = getattr(proc, "returncode", 2)
    if returncode not in (0, 1):
        returncode = 2
    ok_from_client = payload.get("ok")
    passed = returncode == 0 and ok_from_client is not False
    exit_code = 0 if passed else (returncode if returncode != 0 else 1)
    result = dict(payload)
    result.update(
        {
            "command": "excel-daemon",
            "action": action,
            "passed": passed,
            "exitCode": exit_code,
        }
    )
    if isinstance(ok_from_client, bool):
        result["ok"] = ok_from_client
    else:
        result["ok"] = passed
    return result


def manage_excel_daemon_from_args(args: Any) -> dict[str, Any]:
    return manage_excel_daemon(
        action=getattr(args, "action", ""),
        verifier=getattr(args, "verifier", None),
        idle_timeout=getattr(args, "idle_timeout", None),
        pipe_name=getattr(args, "pipe_name", None),
    )
