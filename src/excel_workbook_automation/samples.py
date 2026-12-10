"""Deterministic sample data used by the ``sample`` CLI command and demo.

The sample workbook has two sheets:

* ``销售明细`` — 12 sales rows across three regions and four products,
  with real ``date`` cells, money amounts (``#,##0.00`` format), quantities
  (``#,##0``) and a discount column (``0.0%``), so every writer feature is
  exercised.
* ``通知模板`` — a small template sheet with ``{{key}}`` placeholders for
  the ``fill`` command.

Everything is fixed data — no randomness, no clock — so demo output is
byte-for-byte reproducible.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path

from .convert import write_csv
from .models import Table
from .xlsx_writer import write_workbook

__all__ = ["build_sample_tables", "write_sample_files", "SAMPLE_FILL_DATA"]

SAMPLE_FILL_DATA = {
    "公司": "示例科技有限公司",
    "月份": "2026年12月",
    "负责人": "张三",
    "目标": "120",
}


def build_sample_tables() -> list[Table]:
    """Return the two deterministic sample tables."""
    sales = Table(
        headers=["日期", "区域", "产品", "数量", "单价", "销售额", "折扣", "已回款"],
        rows=[
            [date(2026, 12, 1), "华东", "云服务器", 12, 899.0, 10788.0, 0.05, True],
            [date(2026, 12, 1), "华北", "云服务器", 8, 899.0, 7192.0, 0.0, True],
            [date(2026, 12, 2), "华东", "数据包", 30, 199.0, 5970.0, 0.1, True],
            [date(2026, 12, 2), "华南", "培训课", 5, 1299.0, 6495.0, 0.0, False],
            [date(2026, 12, 3), "华北", "数据包", 22, 199.0, 4378.0, 0.05, True],
            [date(2026, 12, 3), "华南", "云服务器", 15, 899.0, 13485.0, 0.08, True],
            [date(2026, 12, 4), "华东", "培训课", 9, 1299.0, 11691.0, 0.0, False],
            [date(2026, 12, 4), "华北", "咨询服务", 3, 4999.0, 14997.0, 0.0, True],
            [date(2026, 12, 5), "华南", "数据包", 40, 199.0, 7960.0, 0.12, True],
            [date(2026, 12, 5), "华东", "云服务器", 20, 899.0, 17980.0, 0.05, True],
            [date(2026, 12, 6), "华北", "培训课", 7, 1299.0, 9093.0, 0.0, False],
            [date(2026, 12, 6), "华南", "咨询服务", 2, 4999.0, 9998.0, 0.0, True],
        ],
        name="销售明细",
        col_formats={3: "#,##0", 4: "#,##0.00", 5: "#,##0.00", 6: "0.0%"},
    )
    template = Table(
        headers=["项目", "内容"],
        rows=[
            ["标题", "{{公司}} {{月份}} 销售简报"],
            ["负责人", "{{负责人}}"],
            ["月度目标（万元）", "{{目标}}"],
            ["备注", "本简报由 {{公司}} 销售部发布，{{负责人}} 负责汇总。"],
        ],
        name="通知模板",
    )
    return [sales, template]


def write_sample_files(out_dir: str | Path) -> dict[str, Path]:
    """Write ``sales.xlsx`` (both sheets) and ``sales.csv`` (sales sheet)."""
    directory = Path(out_dir)
    directory.mkdir(parents=True, exist_ok=True)
    tables = build_sample_tables()
    xlsx_path = write_workbook(directory / "sales.xlsx", tables)
    csv_path = write_csv(directory / "sales.csv", tables[0])
    return {"xlsx": xlsx_path, "csv": csv_path}
