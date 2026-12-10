"""XLSX reader built on ``zipfile`` + ``xml.etree.ElementTree``.

Reads the parts a real XLSX file contains:

* ``xl/workbook.xml`` for the sheet list, resolved through
  ``xl/_rels/workbook.xml.rels`` (sheet targets may be absolute or relative).
* ``xl/sharedStrings.xml`` — each ``<si>`` may hold several ``<t>`` runs
  (rich text); they are concatenated.
* ``xl/styles.xml`` — number formats decide whether a numeric serial is a
  date.  Date-formatted serials come back as ISO strings
  (``"2026-12-10"`` or ``"2026-12-10T08:30:00"``), documented behaviour.
* Cell types: ``s`` shared string, ``b`` boolean, ``str`` formula string,
  ``inlineStr``, ``e`` error (returned as its text, e.g. ``"#DIV/0!"``),
  ``n``/absent numeric.  Missing cells become ``None``.

Corrupt archives, malformed XML, missing parts and missing files all raise
:class:`WorkbookError` with a clear message.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from .models import Table, WorkbookError, col_letter_to_index, serial_to_datetime

__all__ = ["read_workbook", "read_sheet", "list_sheets", "is_date_format"]

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

#: Built-in Excel number-format ids that denote dates/times.
_BUILTIN_DATE_FORMATS = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47, 50, 57}

_QUOTED_RE = re.compile(r'"[^"]*"')
_BRACKET_RE = re.compile(r"\[[^\]]*\]")
_DATE_TOKEN_RE = re.compile(r"(yyyy|yy|mm|dd|hh|ss|m{1,4}|d{1,4}|h{1,2}|s{1,2})")


def is_date_format(fmt: str) -> bool:
    """Heuristic: does an Excel format code describe a date/time?

    Quoted literals and bracketed sections (colours, locales, elapsed-time
    brackets are stripped conservatively) are removed first; the remainder
    counts as a date format when it contains date tokens such as ``yyyy``,
    ``mm``, ``dd`` or ``hh``.  Pure numeric formats (``0.00``, ``#,##0``,
    ``0.0%``) contain no such letters and return False.
    """
    cleaned = _BRACKET_RE.sub("", _QUOTED_RE.sub("", fmt)).lower()
    if not any(ch.isalpha() for ch in cleaned):
        return False
    # Numeric formats may carry 'e' for scientific notation; drop it so a
    # format like 0.00E+00 is not mistaken for a date.
    cleaned = cleaned.replace("e+", "").replace("e-", "")
    return bool(_DATE_TOKEN_RE.search(cleaned))


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _children(elem: ET.Element, name: str) -> list[ET.Element]:
    return [child for child in elem if _local(child.tag) == name]


def _find_child(elem: ET.Element, name: str) -> ET.Element | None:
    for child in elem:
        if _local(child.tag) == name:
            return child
    return None


def _parse_xml(data: bytes, part: str) -> ET.Element:
    try:
        return ET.fromstring(data)
    except ET.ParseError as exc:
        raise WorkbookError(
            f"XML 解析失败（{part}）：{exc} (malformed XML)"
        ) from exc


def _open_zip(path: str | Path) -> zipfile.ZipFile:
    p = Path(path)
    if not p.exists():
        raise WorkbookError(f"文件不存在：{p} (file not found)")
    if not p.is_file():
        raise WorkbookError(f"不是文件：{p} (not a file)")
    try:
        return zipfile.ZipFile(p)
    except zipfile.BadZipFile as exc:
        raise WorkbookError(
            f"不是有效的 XLSX 文件（zip 损坏）：{p} (corrupt zip archive)"
        ) from exc
    except OSError as exc:
        raise WorkbookError(f"无法打开文件：{p}（{exc}）(cannot open file)") from exc


def _read_part(zf: zipfile.ZipFile, part: str) -> bytes:
    try:
        return zf.read(part)
    except KeyError as exc:
        raise WorkbookError(
            f"XLSX 缺少必需部件：{part} (missing workbook part)"
        ) from exc
    except (zipfile.BadZipFile, OSError, RuntimeError) as exc:
        raise WorkbookError(f"读取 XLSX 部件失败：{part}（{exc}）(corrupt part)") from exc


def _sheet_targets(zf: zipfile.ZipFile) -> list[tuple[str, str]]:
    """Return [(sheet name, part path)] in workbook order."""
    workbook = _parse_xml(_read_part(zf, "xl/workbook.xml"), "xl/workbook.xml")
    rels_root = _parse_xml(
        _read_part(zf, "xl/_rels/workbook.xml.rels"), "xl/_rels/workbook.xml.rels"
    )
    rel_map: dict[str, str] = {}
    for rel in rels_root:
        if _local(rel.tag) != "Relationship":
            continue
        rel_id = rel.get("Id", "")
        target = rel.get("Target", "")
        if target.startswith("/"):
            part = target.lstrip("/")
        elif target.startswith("xl/"):
            part = target
        else:
            part = "xl/" + target
        rel_map[rel_id] = part
    sheets_elem = _find_child(workbook, "sheets")
    if sheets_elem is None:
        raise WorkbookError("工作簿没有 sheets 定义 (no sheets in workbook)")
    result: list[tuple[str, str]] = []
    for sheet in _children(sheets_elem, "sheet"):
        name = sheet.get("name", "Sheet")
        rel_id = sheet.get(f"{{{_REL_NS}}}id") or sheet.get("r:id") or ""
        part = rel_map.get(rel_id)
        if part is None:
            raise WorkbookError(
                f"工作表 {name!r} 的关系 {rel_id!r} 找不到目标部件 (broken sheet relation)"
            )
        result.append((name, part))
    if not result:
        raise WorkbookError("工作簿里没有任何工作表 (workbook has no sheets)")
    return result


def _shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = _parse_xml(_read_part(zf, "xl/sharedStrings.xml"), "xl/sharedStrings.xml")
    strings: list[str] = []
    for si in _children(root, "si"):
        texts = [t.text or "" for t in si.iter() if _local(t.tag) == "t"]
        strings.append("".join(texts))
    return strings


def _date_style_flags(zf: zipfile.ZipFile) -> list[bool]:
    """For each cellXfs index, whether its number format is a date format."""
    if "xl/styles.xml" not in zf.namelist():
        return []
    root = _parse_xml(_read_part(zf, "xl/styles.xml"), "xl/styles.xml")
    custom: dict[int, str] = {}
    num_fmts = _find_child(root, "numFmts")
    if num_fmts is not None:
        for fmt in _children(num_fmts, "numFmt"):
            try:
                custom[int(fmt.get("numFmtId", "0"))] = fmt.get("formatCode", "")
            except ValueError:
                continue
    flags: list[bool] = []
    cell_xfs = _find_child(root, "cellXfs")
    if cell_xfs is not None:
        for xf in _children(cell_xfs, "xf"):
            try:
                fmt_id = int(xf.get("numFmtId", "0"))
            except ValueError:
                fmt_id = 0
            if fmt_id in _BUILTIN_DATE_FORMATS:
                flags.append(True)
            elif fmt_id in custom:
                flags.append(is_date_format(custom[fmt_id]))
            else:
                flags.append(False)
    return flags


def _cell_value(
    cell: ET.Element, strings: list[str], date_flags: list[bool]
) -> Any:
    cell_type = cell.get("t", "n")
    if cell_type == "inlineStr":
        is_elem = _find_child(cell, "is")
        if is_elem is None:
            return None
        return "".join(t.text or "" for t in is_elem.iter() if _local(t.tag) == "t")
    v_elem = _find_child(cell, "v")
    if v_elem is None or v_elem.text is None:
        return None
    raw = v_elem.text
    if cell_type == "s":
        try:
            idx = int(raw)
        except ValueError as exc:
            raise WorkbookError(f"共享字符串索引无效：{raw!r} (bad shared string index)") from exc
        if not 0 <= idx < len(strings):
            raise WorkbookError(
                f"共享字符串索引越界：{idx}（共 {len(strings)} 条）(shared string out of range)"
            )
        return strings[idx]
    if cell_type == "b":
        return raw.strip() in ("1", "true", "TRUE")
    if cell_type in ("str", "e"):
        return raw
    # numeric (t="n" or absent)
    try:
        number = float(raw)
    except ValueError as exc:
        raise WorkbookError(f"数值单元格无法解析：{raw!r} (bad numeric cell)") from exc
    style_raw = cell.get("s")
    is_date = False
    if style_raw is not None:
        try:
            style_idx = int(style_raw)
        except ValueError:
            style_idx = -1
        if 0 <= style_idx < len(date_flags):
            is_date = date_flags[style_idx]
    if is_date:
        moment = serial_to_datetime(number)
        if moment.hour == moment.minute == moment.second == 0:
            return moment.date().isoformat()
        return moment.isoformat()
    if not any(ch in raw for ch in ".eE"):
        return int(number)
    return number


def _parse_sheet(
    zf: zipfile.ZipFile, part: str, name: str, strings: list[str], date_flags: list[bool]
) -> Table:
    root = _parse_xml(_read_part(zf, part), part)
    sheet_data = _find_child(root, "sheetData")
    grid: dict[tuple[int, int], Any] = {}
    max_row = -1
    max_col = -1
    if sheet_data is not None:
        for row_elem in _children(sheet_data, "row"):
            for cell in _children(row_elem, "c"):
                ref = cell.get("r", "")
                match = re.match(r"^([A-Za-z]+)([0-9]+)$", ref)
                if not match:
                    raise WorkbookError(
                        f"单元格引用无效：{ref!r}（{part}）(bad cell reference)"
                    )
                col = col_letter_to_index(match.group(1))
                row = int(match.group(2)) - 1
                grid[(row, col)] = _cell_value(cell, strings, date_flags)
                max_row = max(max_row, row)
                max_col = max(max_col, col)
    if max_row < 0:
        return Table(headers=[], rows=[], name=name)
    width = max_col + 1
    headers = []
    for col in range(width):
        value = grid.get((0, col))
        headers.append("" if value is None else str(value))
    rows: list[list[Any]] = []
    for row in range(1, max_row + 1):
        rows.append([grid.get((row, col)) for col in range(width)])
    return Table(headers=headers, rows=rows, name=name)


def list_sheets(path: str | Path) -> list[str]:
    """Return the sheet names of an XLSX workbook, in order."""
    with _open_zip(path) as zf:
        return [name for name, _ in _sheet_targets(zf)]


def read_workbook(path: str | Path) -> list[Table]:
    """Read every sheet of an XLSX workbook into tables (first row = headers)."""
    with _open_zip(path) as zf:
        targets = _sheet_targets(zf)
        strings = _shared_strings(zf)
        date_flags = _date_style_flags(zf)
        return [_parse_sheet(zf, part, name, strings, date_flags) for name, part in targets]


def read_sheet(
    path: str | Path, sheet: str | int | None = None
) -> Table:
    """Read one sheet by name or 0-based index (default: the first sheet)."""
    tables = read_workbook(path)
    if sheet is None:
        return tables[0]
    if isinstance(sheet, int):
        if not 0 <= sheet < len(tables):
            raise WorkbookError(
                f"工作表索引越界：{sheet}（共 {len(tables)} 张）(sheet index out of range)"
            )
        return tables[sheet]
    for table in tables:
        if table.name == sheet:
            return table
    available = "、".join(t.name for t in tables)
    raise WorkbookError(f"找不到工作表 {sheet!r}，可用：{available} (unknown sheet)")
