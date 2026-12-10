"""Table transforms: merge, split, pivot, template fill, validation.

Semantics (all deterministic, all documented for the oracle tests):

* **Merge** — header union in first-seen order; missing columns become
  ``None``; rows concatenate in input order.  Optional dedupe by key
  columns keeps the first occurrence.  Dedupe keys compare
  ``(type name, value)`` pairs, so ``1`` and ``"1"`` are distinct keys.
* **Split** — group rows by one column's value; ``None``/``""`` go to a
  sheet named ``(空)``; sheet order is first-seen value order.
* **Pivot** — group by key columns, aggregate value columns with
  sum/count/avg/min/max.  Numeric coercion goes through
  :func:`models.to_number` (numeric strings count, booleans and text do
  not).  ``count`` is the non-empty count; sum/avg/min/max ignore
  non-numeric values and yield ``None`` when a group has no numeric
  value.  Output rows are sorted by the key tuple with a mixed-type-safe
  key, and aggregated headers look like ``销售额_sum``.
* **Fill** — replace ``{{key}}`` placeholders in string cells from a
  mapping; reports replacements and missing keys; strict mode raises.
* **Validate** — per-column inferred type (integer/number/boolean/date/
  text/empty/mixed), missing/distinct counts, numeric min/max/mean,
  duplicate-key detection and empty-row count, with text and Markdown
  renderings.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any, Mapping, Sequence

from .models import (
    Table,
    WorkbookError,
    format_cell_text,
    is_empty,
    looks_like_int,
    sanitize_sheet_name,
    sort_key,
    to_number,
)

__all__ = [
    "merge_tables",
    "split_by_column",
    "pivot",
    "AGGREGATIONS",
    "fill_template",
    "FillReport",
    "validate_table",
    "ValidationReport",
    "ColumnReport",
    "infer_value_type",
    "EMPTY_SHEET_NAME",
]

EMPTY_SHEET_NAME = "(空)"
AGGREGATIONS = ("sum", "count", "avg", "min", "max")

_PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
_DATE_TEXT_RE = re.compile(r"^\d{4}-\d{2}-\d{2}([T ]\d{2}:\d{2}(:\d{2})?)?$")


# ---------------------------------------------------------------------------
# Merge
# ---------------------------------------------------------------------------

def _dedupe_key(row: Sequence[Any], indexes: Sequence[int]) -> tuple:
    return tuple((type(row[i]).__name__, row[i]) for i in indexes)


def merge_tables(
    tables: Sequence[Table],
    dedupe_keys: Sequence[str] | None = None,
    name: str = "合并结果",
) -> Table:
    """Merge tables with header-union alignment (see module docstring)."""
    if not tables:
        raise WorkbookError("至少需要一张表才能合并 (no tables to merge)")
    headers: list[str] = []
    for table in tables:
        for header in table.headers:
            if header not in headers:
                headers.append(header)
    rows: list[list[Any]] = []
    for table in tables:
        positions = [table.headers.index(h) if h in table.headers else -1 for h in headers]
        for row in table.rows:
            rows.append([row[p] if p >= 0 else None for p in positions])
    merged = Table(headers=headers, rows=rows, name=name)
    if dedupe_keys:
        indexes = [merged.column_index(k) for k in dedupe_keys]
        seen: set[tuple] = set()
        kept: list[list[Any]] = []
        for row in merged.rows:
            key = _dedupe_key(row, indexes)
            if key in seen:
                continue
            seen.add(key)
            kept.append(row)
        merged = Table(headers=headers, rows=kept, name=name)
    return merged


# ---------------------------------------------------------------------------
# Split
# ---------------------------------------------------------------------------

def split_by_column(table: Table, column: str) -> list[Table]:
    """Split rows into one table per distinct value of *column*."""
    idx = table.column_index(column)
    groups: dict[Any, list[list[Any]]] = {}
    order: list[Any] = []
    for row in table.rows:
        value = row[idx]
        key = None if is_empty(value) else value
        # Unhashable values cannot occur for our cell types, but guard anyway.
        try:
            hash(key)
        except TypeError:
            key = format_cell_text(key)
        if key not in groups:
            groups[key] = []
            order.append(key)
        groups[key].append(list(row))
    result: list[Table] = []
    for key in order:
        sheet_name = EMPTY_SHEET_NAME if key is None else sanitize_sheet_name(format_cell_text(key))
        result.append(
            Table(headers=list(table.headers), rows=groups[key], name=sheet_name)
        )
    return result


# ---------------------------------------------------------------------------
# Pivot
# ---------------------------------------------------------------------------

def _aggregate(values: list[Any], agg: str) -> Any:
    if agg == "count":
        return sum(1 for v in values if not is_empty(v))
    numbers = [n for n in (to_number(v) for v in values) if n is not None]
    if not numbers:
        return None
    if agg == "sum":
        return sum(numbers)
    if agg == "avg":
        return sum(numbers) / len(numbers)
    if agg == "min":
        return min(numbers)
    if agg == "max":
        return max(numbers)
    raise WorkbookError(f"未知聚合方式：{agg}（可用：{', '.join(AGGREGATIONS)}）(unknown aggregation)")


def pivot(
    table: Table,
    keys: Sequence[str],
    values: Sequence[str],
    aggs: Sequence[str] = ("sum",),
    name: str = "透视结果",
) -> Table:
    """Group-by aggregation (see module docstring for exact semantics)."""
    if not keys:
        raise WorkbookError("透视至少需要一个分组列 (pivot needs at least one key column)")
    if not values:
        raise WorkbookError("透视至少需要一个数值列 (pivot needs at least one value column)")
    if not aggs:
        raise WorkbookError("透视至少需要一种聚合方式 (pivot needs at least one aggregation)")
    for agg in aggs:
        if agg not in AGGREGATIONS:
            raise WorkbookError(
                f"未知聚合方式：{agg}（可用：{', '.join(AGGREGATIONS)}）(unknown aggregation)"
            )
    key_indexes = [table.column_index(k) for k in keys]
    value_indexes = [table.column_index(v) for v in values]
    groups: dict[tuple, dict[int, list[Any]]] = {}
    for row in table.rows:
        key = tuple(row[i] for i in key_indexes)
        bucket = groups.setdefault(key, {vi: [] for vi in value_indexes})
        for vi in value_indexes:
            bucket[vi].append(row[vi])
    headers = list(keys) + [f"{v}_{agg}" for v in values for agg in aggs]
    rows: list[list[Any]] = []
    for key in sorted(groups, key=lambda k: tuple(sort_key(v) for v in k)):
        out_row: list[Any] = list(key)
        for vi in value_indexes:
            for agg in aggs:
                out_row.append(_aggregate(groups[key][vi], agg))
        rows.append(out_row)
    return Table(headers=headers, rows=rows, name=name)


# ---------------------------------------------------------------------------
# Template fill
# ---------------------------------------------------------------------------

@dataclass
class FillReport:
    replaced: int = 0          # total placeholder substitutions
    cells_changed: int = 0     # cells whose text changed
    missing_keys: list[str] = field(default_factory=list)  # sorted, unique

    def summary(self) -> str:
        missing = "、".join(self.missing_keys) if self.missing_keys else "无"
        return f"替换 {self.replaced} 处，改动 {self.cells_changed} 个单元格，缺失键：{missing}"


def fill_template(
    table: Table,
    mapping: Mapping[str, Any],
    strict: bool = False,
) -> tuple[Table, FillReport]:
    """Replace ``{{key}}`` placeholders in string cells from *mapping*.

    Returns the filled copy plus a report.  Missing keys keep their
    placeholder text and are listed in the report; with ``strict=True``
    any missing key raises WorkbookError instead.
    """
    report = FillReport()
    missing: set[str] = set()
    new_rows: list[list[Any]] = []
    for row in table.rows:
        new_row: list[Any] = []
        for value in row:
            if not isinstance(value, str) or "{{" not in value:
                new_row.append(value)
                continue

            def _sub(match: re.Match) -> str:
                key = match.group(1).strip()
                if key in mapping:
                    report.replaced += 1
                    return format_cell_text(mapping[key])
                missing.add(key)
                return match.group(0)

            replaced_text = _PLACEHOLDER_RE.sub(_sub, value)
            if replaced_text != value:
                report.cells_changed += 1
            new_row.append(replaced_text)
        new_rows.append(new_row)
    report.missing_keys = sorted(missing)
    if strict and missing:
        raise WorkbookError(
            f"模板缺少键：{'、'.join(report.missing_keys)} (missing template keys)"
        )
    filled = Table(
        headers=list(table.headers),
        rows=new_rows,
        name=table.name,
        col_formats=dict(table.col_formats),
        col_widths=dict(table.col_widths),
    )
    return filled, report


# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------

def infer_value_type(value: Any) -> str:
    """Classify one cell: integer/number/boolean/date/text/empty."""
    if is_empty(value):
        return "empty"
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, int):
        return "integer"
    if isinstance(value, float):
        return "number"
    if isinstance(value, (date, datetime)):
        return "date"
    text = str(value).strip()
    if text.lower() in ("true", "false"):
        return "boolean"
    if looks_like_int(text):
        return "integer"
    if to_number(text) is not None:
        return "number"
    if _DATE_TEXT_RE.match(text):
        return "date"
    return "text"


@dataclass
class ColumnReport:
    name: str
    inferred_type: str
    total: int
    missing: int
    distinct: int
    numeric_min: float | None = None
    numeric_max: float | None = None
    numeric_mean: float | None = None

    @property
    def present(self) -> int:
        return self.total - self.missing


@dataclass
class ValidationReport:
    table_name: str
    row_count: int
    column_count: int
    columns: list[ColumnReport]
    empty_rows: int
    duplicate_keys: list[tuple[tuple, int]] = field(default_factory=list)
    key_columns: list[str] = field(default_factory=list)

    def render_text(self) -> str:
        lines = [
            f"表 {self.table_name}：{self.row_count} 行 × {self.column_count} 列，空行 {self.empty_rows} 行",
        ]
        for col in self.columns:
            line = (
                f"- {col.name}：类型 {col.inferred_type}，缺失 {col.missing}/{col.total}，"
                f"不同值 {col.distinct}"
            )
            if col.numeric_mean is not None:
                line += (
                    f"，数值 min={col.numeric_min:g} max={col.numeric_max:g} "
                    f"mean={col.numeric_mean:g}"
                )
            lines.append(line)
        if self.key_columns:
            if self.duplicate_keys:
                lines.append(f"重复键（{'+'.join(self.key_columns)}）：{len(self.duplicate_keys)} 组")
                for key, count in self.duplicate_keys:
                    shown = " / ".join(format_cell_text(v) for v in key)
                    lines.append(f"  - {shown} × {count}")
            else:
                lines.append(f"重复键（{'+'.join(self.key_columns)}）：无")
        return "\n".join(lines)

    def render_markdown(self) -> str:
        lines = [
            f"# 校验报告：{self.table_name}",
            "",
            f"- 行数：{self.row_count}",
            f"- 列数：{self.column_count}",
            f"- 空行：{self.empty_rows}",
            "",
            "| 列 | 类型 | 缺失 | 不同值 | min | max | mean |",
            "| --- | --- | ---: | ---: | ---: | ---: | ---: |",
        ]
        for col in self.columns:
            def _fmt(v: float | None) -> str:
                return "" if v is None else f"{v:g}"
            lines.append(
                f"| {col.name} | {col.inferred_type} | {col.missing} | {col.distinct} "
                f"| {_fmt(col.numeric_min)} | {_fmt(col.numeric_max)} | {_fmt(col.numeric_mean)} |"
            )
        if self.key_columns:
            lines += ["", f"重复键（{'+'.join(self.key_columns)}）：{len(self.duplicate_keys)} 组"]
            for key, count in self.duplicate_keys:
                shown = " / ".join(format_cell_text(v) for v in key)
                lines.append(f"- {shown} × {count}")
        return "\n".join(lines) + "\n"

    def to_dict(self) -> dict[str, Any]:
        return {
            "table": self.table_name,
            "rows": self.row_count,
            "columns": self.column_count,
            "empty_rows": self.empty_rows,
            "column_reports": [
                {
                    "name": c.name,
                    "type": c.inferred_type,
                    "total": c.total,
                    "missing": c.missing,
                    "distinct": c.distinct,
                    "min": c.numeric_min,
                    "max": c.numeric_max,
                    "mean": c.numeric_mean,
                }
                for c in self.columns
            ],
            "key_columns": list(self.key_columns),
            "duplicate_keys": [
                {"key": [format_cell_text(v) for v in key], "count": count}
                for key, count in self.duplicate_keys
            ],
        }


def _infer_column_type(values: list[Any]) -> str:
    kinds = {infer_value_type(v) for v in values if not is_empty(v)}
    if not kinds:
        return "empty"
    if kinds == {"integer"}:
        return "integer"
    if kinds <= {"integer", "number"}:
        return "number"
    if len(kinds) == 1:
        return next(iter(kinds))
    return "mixed"


def validate_table(
    table: Table, key_columns: Sequence[str] | None = None
) -> ValidationReport:
    """Build a validation report for *table* (see module docstring)."""
    columns: list[ColumnReport] = []
    for idx, header in enumerate(table.headers):
        values = [row[idx] for row in table.rows]
        missing = sum(1 for v in values if is_empty(v))
        distinct = len({format_cell_text(v) for v in values if not is_empty(v)})
        numbers = [n for n in (to_number(v) for v in values) if n is not None]
        columns.append(
            ColumnReport(
                name=header,
                inferred_type=_infer_column_type(values),
                total=len(values),
                missing=missing,
                distinct=distinct,
                numeric_min=min(numbers) if numbers else None,
                numeric_max=max(numbers) if numbers else None,
                numeric_mean=(sum(numbers) / len(numbers)) if numbers else None,
            )
        )
    empty_rows = sum(1 for row in table.rows if all(is_empty(v) for v in row))
    duplicates: list[tuple[tuple, int]] = []
    keys = list(key_columns or [])
    if keys:
        indexes = [table.column_index(k) for k in keys]
        counts: dict[tuple, int] = {}
        for row in table.rows:
            key = tuple(row[i] for i in indexes)
            counts[key] = counts.get(key, 0) + 1
        duplicates = sorted(
            ((k, c) for k, c in counts.items() if c > 1),
            key=lambda item: tuple(sort_key(v) for v in item[0]),
        )
    return ValidationReport(
        table_name=table.name,
        row_count=table.n_rows,
        column_count=table.n_cols,
        columns=columns,
        empty_rows=empty_rows,
        duplicate_keys=duplicates,
        key_columns=keys,
    )
