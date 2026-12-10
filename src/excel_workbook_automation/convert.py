"""CSV <-> XLSX conversion and unified table loading/saving.

CSV rules (documented behaviour):

* Reading tolerates a UTF-8 BOM (``utf-8-sig``) and falls back to
  ``utf-8`` with strict errors reported as :class:`WorkbookError`.
* The first row is the header row.  Short rows are padded with ``None``,
  long rows are truncated to the header width.  Empty fields become
  ``None``.
* With ``coerce=True`` (CSV -> XLSX type inference), fields are converted:
  ``true``/``false`` (any case) become booleans, integer literals become
  ``int``, other numeric literals become ``float``, everything else stays
  a string.  Without coercion every non-empty field stays a string.
* Writing CSV renders ``None`` as an empty field, booleans as
  ``TRUE``/``FALSE`` and dates in ISO format.
"""

from __future__ import annotations

import csv
import io
import re
from pathlib import Path
from typing import Any

from .models import Table, WorkbookError, format_cell_text
from .xlsx_reader import read_sheet, read_workbook
from .xlsx_writer import write_table, write_workbook

__all__ = [
    "read_csv",
    "write_csv",
    "coerce_value",
    "load_table",
    "load_tables",
    "save_table",
    "save_tables",
    "convert_file",
]

_INT_RE = re.compile(r"^[+-]?\d+$")
_FLOAT_RE = re.compile(r"^[+-]?(\d+\.\d*|\.\d+|\d+)([eE][+-]?\d+)?$")


def coerce_value(text: str) -> Any:
    """Infer a typed value from a CSV field (see module docstring)."""
    if text == "":
        return None
    lowered = text.strip().lower()
    if lowered == "true":
        return True
    if lowered == "false":
        return False
    stripped = text.strip()
    if _INT_RE.match(stripped):
        return int(stripped)
    if _FLOAT_RE.match(stripped):
        return float(stripped)
    return text


def read_csv(path: str | Path, coerce: bool = False, name: str | None = None) -> Table:
    """Read a CSV file into a table.  Empty files raise WorkbookError."""
    p = Path(path)
    if not p.exists():
        raise WorkbookError(f"文件不存在：{p} (file not found)")
    try:
        raw = p.read_bytes()
    except OSError as exc:
        raise WorkbookError(f"无法读取文件：{p}（{exc}）(cannot read file)") from exc
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError as exc:
        raise WorkbookError(
            f"CSV 不是 UTF-8 编码：{p}（{exc}）(csv is not utf-8)"
        ) from exc
    reader = csv.reader(io.StringIO(text))
    try:
        records = [row for row in reader]
    except csv.Error as exc:
        raise WorkbookError(f"CSV 解析失败：{p}（{exc}）(csv parse error)") from exc
    # Drop fully-empty trailing lines csv.reader may surface.
    while records and all(field == "" for field in records[-1]):
        records.pop()
    if not records:
        raise WorkbookError(f"CSV 文件为空：{p} (empty csv file)")
    headers = [h.strip() for h in records[0]]
    if not headers or all(h == "" for h in headers):
        raise WorkbookError(f"CSV 缺少表头行：{p} (csv has no header row)")
    rows: list[list[Any]] = []
    for record in records[1:]:
        if coerce:
            rows.append([coerce_value(field) for field in record])
        else:
            rows.append([None if field == "" else field for field in record])
    return Table(headers=headers, rows=rows, name=name or p.stem or "Sheet1")


def write_csv(path: str | Path, table: Table) -> Path:
    """Write a table as UTF-8 CSV (no BOM) with a header row."""
    out = Path(path)
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        with out.open("w", encoding="utf-8", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(table.headers)
            for row in table.rows:
                writer.writerow([format_cell_text(value) for value in row])
    except OSError as exc:
        raise WorkbookError(f"写出 CSV 失败：{out}（{exc}）(cannot write csv)") from exc
    return out


def _suffix(path: str | Path) -> str:
    return Path(path).suffix.lower()


def load_tables(path: str | Path, coerce: bool = False) -> list[Table]:
    """Load every table from an .xlsx (all sheets) or .csv (one table)."""
    suffix = _suffix(path)
    if suffix == ".xlsx":
        return read_workbook(path)
    if suffix == ".csv":
        return [read_csv(path, coerce=coerce)]
    raise WorkbookError(
        f"不支持的文件类型：{path}（仅支持 .xlsx / .csv）(unsupported file type)"
    )


def load_table(
    path: str | Path,
    sheet: str | int | None = None,
    coerce: bool = False,
) -> Table:
    """Load a single table from .xlsx (sheet selectable) or .csv."""
    suffix = _suffix(path)
    if suffix == ".xlsx":
        return read_sheet(path, sheet)
    if suffix == ".csv":
        if sheet not in (None, 0):
            raise WorkbookError("CSV 文件只有一张表，不能按工作表选择 (csv has one table)")
        return read_csv(path, coerce=coerce)
    raise WorkbookError(
        f"不支持的文件类型：{path}（仅支持 .xlsx / .csv）(unsupported file type)"
    )


def save_tables(path: str | Path, tables: list[Table]) -> Path:
    """Save tables to .xlsx (all sheets) or .csv (first table only)."""
    suffix = _suffix(path)
    if suffix == ".xlsx":
        return write_workbook(path, tables)
    if suffix == ".csv":
        if not tables:
            raise WorkbookError("没有可写出的表 (no table to write)")
        return write_csv(path, tables[0])
    raise WorkbookError(
        f"不支持的输出类型：{path}（仅支持 .xlsx / .csv）(unsupported output type)"
    )


def save_table(path: str | Path, table: Table) -> Path:
    return save_tables(path, [table])


def convert_file(
    src: str | Path,
    dst: str | Path,
    sheet: str | int | None = None,
    coerce: bool = False,
) -> Table:
    """Convert one file between CSV and XLSX; returns the converted table.

    XLSX -> CSV converts the selected sheet (default first).  XLSX -> XLSX
    copies every sheet.  CSV -> XLSX honours *coerce* for type inference.
    """
    src_suffix, dst_suffix = _suffix(src), _suffix(dst)
    if src_suffix not in (".xlsx", ".csv"):
        raise WorkbookError(
            f"不支持的输入类型：{src}（仅支持 .xlsx / .csv）(unsupported input type)"
        )
    if dst_suffix not in (".xlsx", ".csv"):
        raise WorkbookError(
            f"不支持的输出类型：{dst}（仅支持 .xlsx / .csv）(unsupported output type)"
        )
    if src_suffix == ".xlsx" and dst_suffix == ".xlsx" and sheet is None:
        tables = read_workbook(src)
        write_workbook(dst, tables)
        return tables[0]
    table = load_table(src, sheet=sheet, coerce=coerce)
    save_table(dst, table)
    return table
