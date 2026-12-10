"""Core data model and value helpers for excel-workbook-automation.

This module defines the in-memory table representation used by every other
module, plus the small pure helpers (column letters, Excel date serials,
sheet-name sanitisation, numeric coercion, display width) that the writer,
reader, transforms and CLI all share.

Design notes
------------
* A :class:`Table` is simply a header row plus a list of row lists.  Cell
  values are restricted to ``None``, ``bool``, ``int``, ``float``, ``str``,
  ``datetime.date`` and ``datetime.datetime`` — exactly the types the XLSX
  writer knows how to serialise.
* Dates read back from XLSX files are returned as ISO strings
  (``"2026-12-10"`` / ``"2026-12-10T08:30:00"``); see ``xlsx_reader``.
* Every user-facing failure raises :class:`WorkbookError` with a clear
  Chinese message (plus an English gloss where it helps), never a bare
  traceback.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import Any, Iterable, Sequence

__all__ = [
    "WorkbookError",
    "Table",
    "col_index_to_letter",
    "col_letter_to_index",
    "cell_ref",
    "parse_cell_ref",
    "sanitize_sheet_name",
    "dedupe_sheet_names",
    "date_to_serial",
    "serial_to_date",
    "serial_to_datetime",
    "is_empty",
    "to_number",
    "display_width",
    "format_cell_text",
    "sort_key",
    "EXCEL_EPOCH",
    "INVALID_SHEET_CHARS",
    "MAX_SHEET_NAME_LEN",
]

#: Excel day zero.  Excel's serial 1 is 1900-01-01 and it famously treats
#: 1900 as a leap year, so the conventional epoch for serials >= 61 is
#: 1899-12-30.
EXCEL_EPOCH = date(1899, 12, 30)

#: Characters Excel forbids in sheet names.
INVALID_SHEET_CHARS = "[]:*?/\\"

#: Excel sheet-name length limit.
MAX_SHEET_NAME_LEN = 31


class WorkbookError(Exception):
    """Raised for every user-facing workbook failure.

    The CLI catches this exception and prints ``错误：<message>`` to stderr,
    exiting with status 2.  Library callers can catch it the same way.
    """


# ---------------------------------------------------------------------------
# Column letter helpers
# ---------------------------------------------------------------------------

def col_index_to_letter(index: int) -> str:
    """Convert a 0-based column index to Excel letters (0 -> "A", 26 -> "AA")."""
    if not isinstance(index, int) or isinstance(index, bool) or index < 0:
        raise WorkbookError(f"列索引必须是非负整数，收到 {index!r} (invalid column index)")
    letters = ""
    n = index + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(ord("A") + rem) + letters
    return letters


def col_letter_to_index(letters: str) -> int:
    """Convert Excel column letters to a 0-based index ("A" -> 0, "AA" -> 26)."""
    if not letters or not letters.isalpha():
        raise WorkbookError(f"列字母无效：{letters!r} (invalid column letters)")
    value = 0
    for ch in letters.upper():
        value = value * 26 + (ord(ch) - ord("A") + 1)
    return value - 1


_CELL_REF_RE = re.compile(r"^([A-Za-z]+)([0-9]+)$")


def cell_ref(row: int, col: int) -> str:
    """Return the A1-style reference for a 0-based (row, col) pair."""
    if row < 0:
        raise WorkbookError(f"行索引必须是非负整数，收到 {row!r} (invalid row index)")
    return f"{col_index_to_letter(col)}{row + 1}"


def parse_cell_ref(ref: str) -> tuple[int, int]:
    """Parse an A1-style reference into a 0-based (row, col) pair."""
    match = _CELL_REF_RE.match(ref.strip())
    if not match:
        raise WorkbookError(f"单元格引用无效：{ref!r} (invalid cell reference)")
    letters, digits = match.groups()
    row = int(digits) - 1
    if row < 0:
        raise WorkbookError(f"单元格引用行号无效：{ref!r} (invalid cell reference)")
    return row, col_letter_to_index(letters)


# ---------------------------------------------------------------------------
# Sheet-name sanitisation
# ---------------------------------------------------------------------------

def sanitize_sheet_name(name: str, fallback: str = "Sheet") -> str:
    """Make *name* a legal Excel sheet name.

    Invalid characters ``[]:*?/\\`` become ``_``, surrounding whitespace and
    apostrophes are trimmed, an empty result falls back to *fallback*, and
    the result is truncated to Excel's 31-character limit.
    """
    cleaned = "".join("_" if ch in INVALID_SHEET_CHARS else ch for ch in str(name))
    cleaned = cleaned.strip().strip("'").strip()
    if not cleaned:
        cleaned = fallback
    return cleaned[:MAX_SHEET_NAME_LEN]


def dedupe_sheet_names(names: Sequence[str]) -> list[str]:
    """Sanitise *names* and make them unique with `` (2)``, `` (3)`` suffixes.

    Comparison is case-insensitive, matching Excel's own rule.  Suffixes are
    fitted inside the 31-character limit by trimming the base name.
    """
    result: list[str] = []
    seen: set[str] = set()
    for raw in names:
        base = sanitize_sheet_name(raw)
        candidate = base
        counter = 2
        while candidate.lower() in seen:
            suffix = f" ({counter})"
            candidate = base[: MAX_SHEET_NAME_LEN - len(suffix)] + suffix
            counter += 1
        seen.add(candidate.lower())
        result.append(candidate)
    return result


# ---------------------------------------------------------------------------
# Excel date serials
# ---------------------------------------------------------------------------

def date_to_serial(value: date | datetime) -> float:
    """Convert a date/datetime to an Excel serial number."""
    if isinstance(value, datetime):
        base = datetime(value.year, value.month, value.day)
        days = (base.date() - EXCEL_EPOCH).days
        fraction = (
            value.hour * 3600 + value.minute * 60 + value.second
            + value.microsecond / 1_000_000
        ) / 86400
        return days + fraction
    if isinstance(value, date):
        return float((value - EXCEL_EPOCH).days)
    raise WorkbookError(f"不是日期值：{value!r} (not a date value)")


def serial_to_datetime(serial: float) -> datetime:
    """Convert an Excel serial number to a naive datetime."""
    if serial < 0:
        raise WorkbookError(f"Excel 日期序号不能为负：{serial} (negative date serial)")
    days = int(serial)
    fraction = serial - days
    seconds = round(fraction * 86400)
    if seconds >= 86400:  # rounding carried into the next day
        days += 1
        seconds -= 86400
    return datetime.combine(EXCEL_EPOCH + timedelta(days=days), datetime.min.time()) + timedelta(seconds=seconds)


def serial_to_date(serial: float) -> date:
    """Convert an Excel serial number to a date (time part discarded)."""
    return serial_to_datetime(serial).date()


# ---------------------------------------------------------------------------
# Value helpers
# ---------------------------------------------------------------------------

def is_empty(value: Any) -> bool:
    """Return True for ``None`` and the empty string."""
    return value is None or value == ""


_INT_RE = re.compile(r"^[+-]?\d+$")
_FLOAT_RE = re.compile(r"^[+-]?(\d+\.\d*|\.\d+|\d+)([eE][+-]?\d+)?$")


def to_number(value: Any) -> float | None:
    """Best-effort numeric coercion used by pivot/validation.

    * ``int``/``float`` (but not ``bool``) pass through as ``float``.
    * Strings are stripped; thousands separators (``,``) are removed and a
      trailing ``%`` divides by 100.  Anything else unparsable yields None.
    * ``bool``, ``None``, dates and other types yield None.
    """
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        text = value.strip().replace(",", "")
        if not text:
            return None
        percent = text.endswith("%")
        if percent:
            text = text[:-1].strip()
        if _FLOAT_RE.match(text):
            number = float(text)
            return number / 100.0 if percent else number
        return None
    return None


def looks_like_int(text: str) -> bool:
    """Return True when *text* is an integer literal (optional sign)."""
    return bool(_INT_RE.match(text.strip()))


def display_width(text: str) -> int:
    """Terminal-style display width: East-Asian wide/fullwidth chars count 2."""
    width = 0
    for ch in text:
        width += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
    return width


def format_cell_text(value: Any) -> str:
    """Render a cell value as the plain text used for CSV/sheet naming."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float):
        if value == int(value) and abs(value) < 1e15:
            return str(int(value))
        return repr(value)
    return str(value)


def sort_key(value: Any) -> tuple[int, float, str]:
    """Deterministic mixed-type sort key: None < bool < number < text."""
    if value is None:
        return (0, 0.0, "")
    if isinstance(value, bool):
        return (1, 1.0 if value else 0.0, "")
    if isinstance(value, (int, float)):
        return (2, float(value), "")
    if isinstance(value, (date, datetime)):
        return (3, 0.0, value.isoformat())
    return (4, 0.0, str(value))


# ---------------------------------------------------------------------------
# Table model
# ---------------------------------------------------------------------------

@dataclass
class Table:
    """A rectangular table: a header row plus data rows.

    ``col_formats`` maps a 0-based column index to an Excel number-format
    string such as ``"0.00"`` or ``"#,##0"``; ``col_widths`` maps a column
    index to an explicit width override.  Both are honoured by the XLSX
    writer and ignored elsewhere.
    """

    headers: list[str]
    rows: list[list[Any]] = field(default_factory=list)
    name: str = "Sheet1"
    col_formats: dict[int, str] = field(default_factory=dict)
    col_widths: dict[int, float] = field(default_factory=dict)

    def __post_init__(self) -> None:
        self.headers = ["" if h is None else str(h) for h in self.headers]
        width = len(self.headers)
        normalised: list[list[Any]] = []
        for row in self.rows:
            cells = list(row)
            if len(cells) < width:
                cells.extend([None] * (width - len(cells)))
            elif len(cells) > width:
                cells = cells[:width]
            normalised.append(cells)
        self.rows = normalised

    # -- shape ------------------------------------------------------------
    @property
    def n_rows(self) -> int:
        return len(self.rows)

    @property
    def n_cols(self) -> int:
        return len(self.headers)

    def __len__(self) -> int:
        return len(self.rows)

    def __iter__(self):
        return iter(self.rows)

    # -- column access ------------------------------------------------------
    def column_index(self, name: str) -> int:
        """Return the index of column *name* or raise WorkbookError."""
        try:
            return self.headers.index(name)
        except ValueError:
            available = "、".join(self.headers) if self.headers else "（无列）"
            raise WorkbookError(
                f"找不到列 {name!r}，可用列：{available} (unknown column)"
            ) from None

    def has_column(self, name: str) -> bool:
        return name in self.headers

    def column(self, name: str) -> list[Any]:
        """Return all values of column *name* as a list."""
        idx = self.column_index(name)
        return [row[idx] for row in self.rows]

    def column_by_index(self, idx: int) -> list[Any]:
        if not 0 <= idx < self.n_cols:
            raise WorkbookError(
                f"列索引越界：{idx}，表共有 {self.n_cols} 列 (column index out of range)"
            )
        return [row[idx] for row in self.rows]

    # -- row access ---------------------------------------------------------
    def add_row(self, row: Sequence[Any]) -> None:
        """Append a row, padding short rows with None and truncating long ones."""
        cells = list(row)
        if len(cells) < self.n_cols:
            cells.extend([None] * (self.n_cols - len(cells)))
        self.rows.append(cells[: self.n_cols])

    def row_dict(self, index: int) -> dict[str, Any]:
        if not 0 <= index < self.n_rows:
            raise WorkbookError(
                f"行索引越界：{index}，表共有 {self.n_rows} 行 (row index out of range)"
            )
        return dict(zip(self.headers, self.rows[index]))

    def to_records(self) -> list[dict[str, Any]]:
        return [dict(zip(self.headers, row)) for row in self.rows]

    @classmethod
    def from_records(
        cls, records: Iterable[dict[str, Any]], name: str = "Sheet1"
    ) -> "Table":
        """Build a table from dict records; headers follow first-seen key order."""
        headers: list[str] = []
        materialised = list(records)
        for record in materialised:
            for key in record:
                if key not in headers:
                    headers.append(key)
        rows = [[record.get(h) for h in headers] for record in materialised]
        return cls(headers=headers, rows=rows, name=name)

    def copy(self, name: str | None = None) -> "Table":
        return Table(
            headers=list(self.headers),
            rows=[list(row) for row in self.rows],
            name=self.name if name is None else name,
            col_formats=dict(self.col_formats),
            col_widths=dict(self.col_widths),
        )

    def select_columns(self, names: Sequence[str]) -> "Table":
        """Return a new table with only *names* columns, in the given order."""
        indexes = [self.column_index(n) for n in names]
        return Table(
            headers=list(names),
            rows=[[row[i] for i in indexes] for row in self.rows],
            name=self.name,
        )

    def is_empty_table(self) -> bool:
        return self.n_rows == 0 and self.n_cols == 0
