"""Benchmarks for excel-workbook-automation (real measured numbers).

Stages:
1. Write + read a 20,000-row workbook (8 columns, mixed types).
2. Pivot aggregation over 50,000 rows (2 keys, 2 value columns, 3 aggs).
3. Merge 10 files of 5,000 rows each (header-union alignment).
"""

from __future__ import annotations

import sys
import tempfile
import time
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from excel_workbook_automation import (  # noqa: E402
    Table,
    merge_tables,
    pivot,
    read_sheet,
    write_workbook,
)

REGIONS = ["华东", "华北", "华南", "华中", "西南"]
PRODUCTS = ["云服务器", "数据包", "培训课", "咨询服务"]


def make_table(rows: int, offset: int = 0) -> Table:
    data = []
    for i in range(rows):
        n = i + offset
        data.append([
            date(2026, 12, 1 + (n % 28)),
            REGIONS[n % len(REGIONS)],
            PRODUCTS[n % len(PRODUCTS)],
            (n % 50) + 1,
            199.0 + (n % 7) * 100,
            ((n % 50) + 1) * (199.0 + (n % 7) * 100),
            (n % 5) * 0.02,
            n % 3 != 0,
        ])
    return Table(
        headers=["日期", "区域", "产品", "数量", "单价", "销售额", "折扣", "已回款"],
        rows=data,
        name="销售明细",
        col_formats={3: "#,##0", 4: "#,##0.00", 5: "#,##0.00", 6: "0.0%"},
    )


def main() -> int:
    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp)

        table20k = make_table(20_000)
        start = time.perf_counter()
        write_workbook(work / "big.xlsx", [table20k])
        write_s = time.perf_counter() - start
        start = time.perf_counter()
        loaded = read_sheet(work / "big.xlsx")
        read_s = time.perf_counter() - start
        assert loaded.n_rows == 20_000
        print(f"write 20000 rows: {write_s:.3f}s")
        print(f"read 20000 rows: {read_s:.3f}s")
        print(f"write+read total: {write_s + read_s:.3f}s ({20000 / (write_s + read_s):,.0f} rows/s)")

        table50k = make_table(50_000)
        start = time.perf_counter()
        result = pivot(table50k, keys=["区域", "产品"], values=["销售额", "数量"], aggs=["sum", "count", "avg"])
        pivot_s = time.perf_counter() - start
        print(f"pivot 50000 rows -> {result.n_rows} groups: {pivot_s:.3f}s ({50000 / pivot_s:,.0f} rows/s)")

        parts = [make_table(5_000, offset=k * 5_000) for k in range(10)]
        start = time.perf_counter()
        merged = merge_tables(parts)
        merge_s = time.perf_counter() - start
        assert merged.n_rows == 50_000
        print(f"merge 10 files x 5000 rows: {merge_s:.3f}s ({50000 / merge_s:,.0f} rows/s)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
