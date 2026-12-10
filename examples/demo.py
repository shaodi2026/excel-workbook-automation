"""Deterministic end-to-end demo for excel-workbook-automation.

Runs: sample -> pivot -> split -> fill -> validate -> merge -> batch,
printing a stable summary (no timestamps, no absolute paths) so the
output can be embedded verbatim in the README.
"""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from excel_workbook_automation import (  # noqa: E402
    SAMPLE_FILL_DATA,
    fill_template,
    list_sheets,
    merge_tables,
    pivot,
    process_folder,
    read_sheet,
    read_workbook,
    split_by_column,
    validate_table,
    write_sample_files,
)


def main() -> int:
    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp)
        paths = write_sample_files(work)
        print("Sample workbook: sales.xlsx + sales.csv")
        print(f"Sheets: {', '.join(list_sheets(paths['xlsx']))}")

        sales = read_sheet(paths["xlsx"], "销售明细")
        print(f"Sales table: {sales.n_rows} rows x {sales.n_cols} cols")
        print(f"First row: {sales.rows[0]}")

        result = pivot(
            sales, keys=["区域"], values=["销售额", "数量"], aggs=["sum", "count", "avg"]
        )
        print("\nPivot by 区域:")
        print(" | ".join(result.headers))
        for row in result.rows:
            print(" | ".join(f"{v:.2f}" if isinstance(v, float) else str(v) for v in row))

        parts = split_by_column(sales, "区域")
        print("\nSplit by 区域:")
        for part in parts:
            print(f"  {part.name}: {part.n_rows} rows")

        template = read_sheet(paths["xlsx"], "通知模板")
        filled, report = fill_template(template, SAMPLE_FILL_DATA)
        print("\nTemplate fill:")
        for row in filled.rows:
            print(f"  {row[0]}: {row[1]}")
        print(f"  {report.summary()}")

        report_v = validate_table(sales, key_columns=["日期", "区域", "产品"])
        print("\nValidation:")
        print(report_v.render_text())

        tables = read_workbook(paths["xlsx"])
        merged = merge_tables([tables[0], tables[0]], dedupe_keys=["日期", "区域", "产品"])
        print(f"\nMerge self with dedupe: {merged.n_rows} rows (from 24)")

        batch_dir = work / "batch_in"
        batch_dir.mkdir()
        written = write_sample_files(batch_dir)
        written["csv"].unlink()  # keep only the workbook for a tidy demo
        (batch_dir / "broken.xlsx").write_bytes(b"not a zip")
        summary = process_folder(batch_dir, work / "batch_out")
        print("\nBatch (one corrupt file does not abort the batch):")
        print(f"  total={summary.total} succeeded={summary.succeeded} failed={summary.failed}")
        for result in summary.results:
            if result.ok:
                print(f"  OK {result.file}: {result.rows} rows x {result.columns} cols -> {result.output}")
            else:
                print(f"  FAIL {result.file}: corrupt zip archive")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
