"""Lightweight shared error type and failure helper (no third-party imports)."""

from __future__ import annotations


class _FillError(Exception):
    def __init__(
        self, failure_type: str, message: str, *, exit_code: int = 2
    ) -> None:
        super().__init__(message)
        self.failure_type = failure_type
        self.message = message
        self.exit_code = exit_code


def _fail(failure_type: str, message: str, *, exit_code: int = 2) -> None:
    raise _FillError(failure_type, message, exit_code=exit_code)
