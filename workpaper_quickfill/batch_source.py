"""Batch-local reuse of source rows, never of job-specific audit decisions."""

from collections import Counter
from functools import partial
from hashlib import sha256
from io import BytesIO
from sys import getsizeof


class BatchLedgers:
    """Cache only complete ledger streams from identical workbook bytes."""

    def __init__(self, paths):
        self.shared = {p for p, count in Counter(paths).items() if count > 1}
        self.remaining = 48 * 1024 * 1024
        self.cache = {}

    def source(self, path):
        # Hash exactly what openpyxl sees, even if a file is replaced between jobs.
        limit = 16 * 1024 * 1024
        if (path not in self.shared or path.suffix.lower() not in (".xlsx", ".xlsm")
                or path.stat().st_size > limit):
            return path, None
        with path.open("rb") as handle:
            content = handle.read(limit + 1)
        if len(content) > limit:
            return path, None
        return BytesIO(content), partial(self._rows, sha256(content).digest())

    def _rows(self, digest, sheet, width):
        key = digest, sheet.title, width
        if key in self.cache:
            yield from self.cache[key]
            return
        rows = []
        size = 0
        for row in sheet.iter_rows(max_col=width, values_only=True):
            if rows is not None:
                size += getsizeof(row) + 16 + sum(map(getsizeof, row))
                if size <= self.remaining:
                    rows.append(row)
                else:
                    rows = None
            yield row
        # Exceptions and early termination must never expose a partial worksheet.
        if rows is not None:
            self.cache[key] = rows
            self.remaining -= size
