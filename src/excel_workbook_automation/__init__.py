"""excel-workbook-automation: zero-dependency XLSX/CSV workbook automation.

Pure Python 3.11+ standard library.  Real .xlsx reading/writing via
``zipfile`` + XML, plus merge / split / pivot / template-fill / validation
transforms and folder batch processing.

Quick start::

    from excel_workbook_automation import Table, write_workbook, read_sheet, pivot

    table = Table(headers=["区域", "销售额"], rows=[["华东", 100], ["华东", 50]])
    write_workbook("sales.xlsx", [table])
    result = pivot(read_sheet("sales.xlsx"), keys=["区域"], values=["销售额"])
"""

from .batch import BatchSummary, FileResult, process_folder
from .convert import (
    coerce_value,
    convert_file,
    load_table,
    load_tables,
    read_csv,
    save_table,
    save_tables,
    write_csv,
)
from .models import (
    Table,
    WorkbookError,
    col_index_to_letter,
    col_letter_to_index,
    date_to_serial,
    dedupe_sheet_names,
    sanitize_sheet_name,
    serial_to_date,
    serial_to_datetime,
    to_number,
)
from .samples import SAMPLE_FILL_DATA, build_sample_tables, write_sample_files
from .transform import (
    AGGREGATIONS,
    FillReport,
    ValidationReport,
    fill_template,
    merge_tables,
    pivot,
    split_by_column,
    validate_table,
)
from .xlsx_reader import is_date_format, list_sheets, read_sheet, read_workbook
from .xlsx_writer import compute_column_widths, write_table, write_workbook

__version__ = "1.0.0"

__all__ = [
    "__version__",
    "Table",
    "WorkbookError",
    "col_index_to_letter",
    "col_letter_to_index",
    "sanitize_sheet_name",
    "dedupe_sheet_names",
    "date_to_serial",
    "serial_to_date",
    "serial_to_datetime",
    "to_number",
    "write_workbook",
    "write_table",
    "compute_column_widths",
    "read_workbook",
    "read_sheet",
    "list_sheets",
    "is_date_format",
    "read_csv",
    "write_csv",
    "coerce_value",
    "load_table",
    "load_tables",
    "save_table",
    "save_tables",
    "convert_file",
    "merge_tables",
    "split_by_column",
    "pivot",
    "AGGREGATIONS",
    "fill_template",
    "FillReport",
    "validate_table",
    "ValidationReport",
    "process_folder",
    "BatchSummary",
    "FileResult",
    "build_sample_tables",
    "write_sample_files",
    "SAMPLE_FILL_DATA",
]
