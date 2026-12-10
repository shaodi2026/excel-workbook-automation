"""XLSX writer built purely on ``zipfile`` + XML string assembly.

An .xlsx file is a zip archive of XML parts.  This writer emits the minimal
but complete part set Excel and other readers expect:

* ``[Content_Types].xml``
* ``_rels/.rels``
* ``xl/workbook.xml`` + ``xl/_rels/workbook.xml.rels``
* ``xl/sharedStrings.xml`` (deduplicated string table)
* ``xl/styles.xml`` (bold header font + custom number formats)
* ``xl/worksheets/sheetN.xml`` per sheet (freeze panes + column widths)

Supported cell values: ``None``/``""`` (empty), ``bool``, ``int``, ``float``,
``str``, ``datetime.date`` and ``datetime.datetime`` (written as Excel
serials with a date format).  Formulas, charts, images and macros are out of
scope by design.
"""

from __future__ import annotations

import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any, Sequence
from xml.sax.saxutils import escape

from .models import (
    Table,
    WorkbookError,
    cell_ref,
    date_to_serial,
    dedupe_sheet_names,
    display_width,
    format_cell_text,
)

__all__ = ["write_workbook", "write_table", "compute_column_widths"]

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

DEFAULT_DATE_FORMAT = "yyyy-mm-dd"
DEFAULT_DATETIME_FORMAT = "yyyy-mm-dd hh:mm:ss"

_MIN_WIDTH = 8.0
_MAX_WIDTH = 50.0
_WIDTH_PADDING = 2.0


def compute_column_widths(table: Table) -> list[float]:
    """Auto column widths from content (CJK-aware), capped, with overrides.

    Width = max display width over header and cells + padding, clamped to
    [8, 50].  An explicit ``table.col_widths`` entry always wins.
    """
    widths: list[float] = []
    for idx, header in enumerate(table.headers):
        widest = display_width(header)
        for row in table.rows:
            text = format_cell_text(row[idx])
            if text:
                widest = max(widest, display_width(text))
        width = min(_MAX_WIDTH, max(_MIN_WIDTH, widest + _WIDTH_PADDING))
        if idx in table.col_widths:
            width = float(table.col_widths[idx])
        widths.append(width)
    return widths


class _StyleBook:
    """Collects number formats and maps (bold, format) pairs to xf indexes."""

    def __init__(self) -> None:
        self._formats: list[str] = []  # custom formats, id = 164 + position
        self._xf_index: dict[tuple[bool, str | None], int] = {(False, None): 0, (True, None): 1}
        self._xfs: list[tuple[bool, str | None]] = [(False, None), (True, None)]

    def format_id(self, fmt: str) -> int:
        if fmt not in self._formats:
            self._formats.append(fmt)
        return 164 + self._formats.index(fmt)

    def xf(self, bold: bool, fmt: str | None) -> int:
        key = (bold, fmt)
        if key not in self._xf_index:
            if fmt is not None:
                self.format_id(fmt)  # register before render() emits <numFmts>
            self._xf_index[key] = len(self._xfs)
            self._xfs.append(key)
        return self._xf_index[key]

    def render(self) -> str:
        parts = [f'<styleSheet xmlns="{_MAIN_NS}">']
        if self._formats:
            parts.append(f'<numFmts count="{len(self._formats)}">')
            for pos, fmt in enumerate(self._formats):
                parts.append(
                    f'<numFmt numFmtId="{164 + pos}" formatCode="{escape(fmt, {chr(34): "&quot;"})}"/>'
                )
            parts.append("</numFmts>")
        parts.append('<fonts count="2">')
        parts.append('<font><sz val="11"/><name val="Calibri"/></font>')
        parts.append('<font><b/><sz val="11"/><name val="Calibri"/></font>')
        parts.append("</fonts>")
        parts.append('<fills count="2"><fill><patternFill patternType="none"/></fill>'
                     '<fill><patternFill patternType="gray125"/></fill></fills>')
        parts.append('<borders count="1"><border/></borders>')
        parts.append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
        parts.append(f'<cellXfs count="{len(self._xfs)}">')
        for bold, fmt in self._xfs:
            font_id = 1 if bold else 0
            if fmt is None:
                parts.append(f'<xf numFmtId="0" fontId="{font_id}" fillId="0" borderId="0" xfId="0" applyFont="1"/>')
            else:
                parts.append(
                    f'<xf numFmtId="{self.format_id(fmt)}" fontId="{font_id}" fillId="0" '
                    f'borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>'
                )
        parts.append("</cellXfs>")
        parts.append('<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')
        parts.append("</styleSheet>")
        return "".join(parts)


class _SharedStrings:
    """Deduplicated shared-string table preserving first-seen order."""

    def __init__(self) -> None:
        self._index: dict[str, int] = {}
        self._values: list[str] = []
        self.total = 0

    def add(self, text: str) -> int:
        self.total += 1
        if text not in self._index:
            self._index[text] = len(self._values)
            self._values.append(text)
        return self._index[text]

    @property
    def unique_count(self) -> int:
        return len(self._values)

    def render(self) -> str:
        parts = [
            f'<sst xmlns="{_MAIN_NS}" count="{self.total}" uniqueCount="{self.unique_count}">'
        ]
        for value in self._values:
            preserve = ' xml:space="preserve"' if value != value.strip() else ""
            parts.append(f"<si><t{preserve}>{escape(value)}</t></si>")
        parts.append("</sst>")
        return "".join(parts)


def _number_text(value: int | float) -> str:
    if isinstance(value, int):
        return str(value)
    if value != value or value in (float("inf"), float("-inf")):
        raise WorkbookError(f"无法写入非有限数值：{value} (non-finite number)")
    return repr(value)


def _cell_xml(
    row_idx: int,
    col_idx: int,
    value: Any,
    bold: bool,
    fmt: str | None,
    strings: _SharedStrings,
    styles: _StyleBook,
) -> str:
    ref = cell_ref(row_idx, col_idx)
    if value is None or value == "":
        xf = styles.xf(bold, fmt)
        return f'<c r="{ref}" s="{xf}"/>' if xf else f'<c r="{ref}"/>'
    if isinstance(value, bool):
        xf = styles.xf(bold, fmt)
        style = f' s="{xf}"' if xf else ""
        return f'<c r="{ref}"{style} t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, datetime):
        xf = styles.xf(bold, fmt or DEFAULT_DATETIME_FORMAT)
        return f'<c r="{ref}" s="{xf}"><v>{_number_text(date_to_serial(value))}</v></c>'
    if isinstance(value, date):
        xf = styles.xf(bold, fmt or DEFAULT_DATE_FORMAT)
        return f'<c r="{ref}" s="{xf}"><v>{_number_text(date_to_serial(value))}</v></c>'
    if isinstance(value, (int, float)):
        xf = styles.xf(bold, fmt)
        style = f' s="{xf}"' if xf else ""
        return f'<c r="{ref}"{style}><v>{_number_text(value)}</v></c>'
    text = str(value)
    xf = styles.xf(bold, fmt)
    style = f' s="{xf}"' if xf else ""
    return f'<c r="{ref}"{style} t="s"><v>{strings.add(text)}</v></c>'


def _sheet_xml(table: Table, strings: _SharedStrings, styles: _StyleBook) -> str:
    parts = [f'<worksheet xmlns="{_MAIN_NS}" xmlns:r="{_REL_NS}">']
    parts.append("<sheetViews><sheetView workbookViewId=\"0\">")
    if table.headers:
        parts.append(
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>'
        )
    parts.append("</sheetView></sheetViews>")
    widths = compute_column_widths(table)
    if widths:
        parts.append("<cols>")
        for idx, width in enumerate(widths):
            parts.append(
                f'<col min="{idx + 1}" max="{idx + 1}" width="{width:.2f}" customWidth="1"/>'
            )
        parts.append("</cols>")
    parts.append("<sheetData>")
    if table.headers:
        cells = "".join(
            _cell_xml(0, idx, header, True, table.col_formats.get(idx), strings, styles)
            for idx, header in enumerate(table.headers)
        )
        parts.append(f'<row r="1">{cells}</row>')
        for r, row in enumerate(table.rows, start=1):
            cells = "".join(
                _cell_xml(r, idx, value, False, table.col_formats.get(idx), strings, styles)
                for idx, value in enumerate(row)
            )
            parts.append(f'<row r="{r + 1}">{cells}</row>')
    parts.append("</sheetData></worksheet>")
    return "".join(parts)


def _content_types(sheet_count: int) -> str:
    parts = [f'<Types xmlns="{_CT_NS}">']
    parts.append('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>')
    parts.append('<Default Extension="xml" ContentType="application/xml"/>')
    parts.append('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>')
    for i in range(1, sheet_count + 1):
        parts.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    parts.append('<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')
    parts.append('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
    parts.append("</Types>")
    return "".join(parts)


def _root_rels() -> str:
    return (
        f'<Relationships xmlns="{_PKG_REL_NS}">'
        f'<Relationship Id="rId1" Type="{_REL_NS}/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )


def _workbook_xml(names: Sequence[str]) -> str:
    parts = [f'<workbook xmlns="{_MAIN_NS}" xmlns:r="{_REL_NS}"><sheets>']
    for i, name in enumerate(names, start=1):
        parts.append(
            f'<sheet name="{escape(name, {chr(34): "&quot;"})}" sheetId="{i}" r:id="rId{i}"/>'
        )
    parts.append("</sheets></workbook>")
    return "".join(parts)


def _workbook_rels(sheet_count: int) -> str:
    parts = [f'<Relationships xmlns="{_PKG_REL_NS}">']
    for i in range(1, sheet_count + 1):
        parts.append(
            f'<Relationship Id="rId{i}" Type="{_REL_NS}/worksheet" Target="worksheets/sheet{i}.xml"/>'
        )
    parts.append(
        f'<Relationship Id="rId{sheet_count + 1}" Type="{_REL_NS}/sharedStrings" Target="sharedStrings.xml"/>'
    )
    parts.append(
        f'<Relationship Id="rId{sheet_count + 2}" Type="{_REL_NS}/styles" Target="styles.xml"/>'
    )
    parts.append("</Relationships>")
    return "".join(parts)


def write_workbook(path: str | Path, tables: Sequence[Table]) -> Path:
    """Write *tables* as sheets of one XLSX workbook at *path*.

    Sheet names come from ``table.name`` and are sanitised + deduplicated.
    Parent directories are created.  Returns the written path.
    """
    if not tables:
        raise WorkbookError("至少需要一张表才能写出工作簿 (no tables to write)")
    out = Path(path)
    names = dedupe_sheet_names([t.name for t in tables])
    strings = _SharedStrings()
    styles = _StyleBook()
    # Render sheets first so the shared-string table and style book are
    # complete before their own parts are serialised.
    sheet_parts = [_sheet_xml(table, strings, styles) for table in tables]
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", _content_types(len(tables)))
            zf.writestr("_rels/.rels", _root_rels())
            zf.writestr("xl/workbook.xml", _workbook_xml(names))
            zf.writestr("xl/_rels/workbook.xml.rels", _workbook_rels(len(tables)))
            zf.writestr("xl/sharedStrings.xml", strings.render())
            zf.writestr("xl/styles.xml", styles.render())
            for i, part in enumerate(sheet_parts, start=1):
                zf.writestr(f"xl/worksheets/sheet{i}.xml", part)
    except OSError as exc:
        raise WorkbookError(f"写出工作簿失败：{out}（{exc}）(cannot write workbook)") from exc
    return out


def write_table(path: str | Path, table: Table) -> Path:
    """Write a single table as a one-sheet workbook."""
    return write_workbook(path, [table])
