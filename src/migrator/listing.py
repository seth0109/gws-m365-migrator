"""The CSV a housekeeping command writes next to its summary: one row for every
message it looked at twice, so the list can be read before anything is moved.

These files hold real subjects and addresses. Their default names end in
`_manifest.csv`, which is gitignored; keep any new one under that pattern.
"""
from __future__ import annotations

import csv
from pathlib import Path
from types import TracebackType
from typing import IO, Any

# A spreadsheet runs a cell that starts with one of these as a formula, and a
# subject line is text chosen by whoever sent the message.
_FORMULA_START = ("=", "+", "-", "@", "\t", "\r")


def cell(value: object) -> str:
    """`value` as a CSV cell a spreadsheet shows as text."""
    text = "" if value is None else str(value)
    return f"'{text}" if text.startswith(_FORMULA_START) else text


class DetailWriter:
    """Rows written and flushed one at a time: a long run that is interrupted
    still leaves the list of what it had done. `path=None` writes nothing."""

    def __init__(self, path: Path | None, columns: list[str]) -> None:
        self.rows = 0
        self._columns = columns
        self._fh: IO[str] | None = None
        self._writer: Any = None
        if path is not None:
            # utf-8-sig: Excel reads a bare UTF-8 CSV as the local code page.
            self._fh = open(path, "w", newline="", encoding="utf-8-sig")
            self._writer = csv.DictWriter(self._fh, fieldnames=columns)
            self._writer.writeheader()
            self._fh.flush()

    def add(self, **values: object) -> None:
        self.rows += 1
        if self._fh is None:
            return
        self._writer.writerow({name: cell(values.get(name)) for name in self._columns})
        self._fh.flush()

    def close(self) -> None:
        if self._fh is not None:
            self._fh.close()
            self._fh = None

    def __enter__(self) -> DetailWriter:
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        self.close()
