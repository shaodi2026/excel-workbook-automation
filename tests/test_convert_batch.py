"""Tests for CSV conversion, unified load/save, and batch processing."""

import json
import tempfile
import unittest
from pathlib import Path

from excel_workbook_automation.batch import process_folder
from excel_workbook_automation.convert import (
    coerce_value,
    convert_file,
    load_table,
    read_csv,
    save_table,
    write_csv,
)
from excel_workbook_automation.models import Table, WorkbookError
from excel_workbook_automation.xlsx_writer import write_workbook


class ConvertBase(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()


class TestCsv(ConvertBase):
    def test_read_basic(self):
        path = self.dir / "a.csv"
        path.write_text("区域,销售额\n华东,100\n华北,50\n", encoding="utf-8")
        table = read_csv(path)
        self.assertEqual(table.headers, ["区域", "销售额"])
        self.assertEqual(table.rows, [["华东", "100"], ["华北", "50"]])

    def test_read_utf8_bom(self):
        path = self.dir / "bom.csv"
        path.write_bytes("区域,值\n华东,1\n".encode("utf-8-sig"))
        table = read_csv(path)
        self.assertEqual(table.headers, ["区域", "值"])

    def test_read_empty_field_none(self):
        path = self.dir / "a.csv"
        path.write_text("a,b\n1,\n,2\n", encoding="utf-8")
        self.assertEqual(read_csv(path).rows, [["1", None], [None, "2"]])

    def test_read_short_row_padded(self):
        path = self.dir / "a.csv"
        path.write_text("a,b,c\n1\n", encoding="utf-8")
        self.assertEqual(read_csv(path).rows, [["1", None, None]])

    def test_read_coerce(self):
        path = self.dir / "a.csv"
        path.write_text("i,f,b,s\n42,3.14,true,hello\n-7,0.5,FALSE,007x\n", encoding="utf-8")
        table = read_csv(path, coerce=True)
        self.assertEqual(table.rows[0], [42, 3.14, True, "hello"])
        self.assertEqual(table.rows[1], [-7, 0.5, False, "007x"])

    def test_read_missing_file(self):
        with self.assertRaises(WorkbookError):
            read_csv(self.dir / "nope.csv")

    def test_read_empty_file(self):
        path = self.dir / "empty.csv"
        path.write_text("", encoding="utf-8")
        with self.assertRaises(WorkbookError):
            read_csv(path)

    def test_read_non_utf8(self):
        path = self.dir / "gbk.csv"
        path.write_bytes("区域\n华东\n".encode("gbk"))
        with self.assertRaises(WorkbookError):
            read_csv(path)

    def test_write_and_read_back(self):
        table = Table(headers=["区域", "值", "标记"], rows=[["华东", 1.5, True], ["华北", None, False]])
        path = self.dir / "out.csv"
        write_csv(path, table)
        text = path.read_text(encoding="utf-8")
        self.assertIn("华东,1.5,TRUE", text)
        loaded = read_csv(path, coerce=True)
        self.assertEqual(loaded.rows[0], ["华东", 1.5, True])

    def test_coerce_value(self):
        self.assertIsNone(coerce_value(""))
        self.assertEqual(coerce_value("42"), 42)
        self.assertEqual(coerce_value("4.2"), 4.2)
        self.assertEqual(coerce_value("TRUE"), True)
        self.assertEqual(coerce_value("false"), False)
        self.assertEqual(coerce_value("abc"), "abc")
        self.assertEqual(coerce_value("1e3"), 1000.0)


class TestConvertFile(ConvertBase):
    def test_csv_to_xlsx(self):
        src = self.dir / "a.csv"
        src.write_text("区域,销售额\n华东,100\n", encoding="utf-8")
        dst = self.dir / "a.xlsx"
        table = convert_file(src, dst, coerce=True)
        self.assertEqual(table.rows, [["华东", 100]])
        self.assertTrue(dst.exists())

    def test_xlsx_to_csv(self):
        src = self.dir / "a.xlsx"
        write_workbook(src, [Table(headers=["区域", "值"], rows=[["华东", 3.5]])])
        dst = self.dir / "a.csv"
        convert_file(src, dst)
        self.assertEqual(read_csv(dst).rows, [["华东", "3.5"]])

    def test_xlsx_to_csv_sheet_selection(self):
        src = self.dir / "a.xlsx"
        write_workbook(src, [Table(headers=["x"], rows=[[1]], name="甲"),
                             Table(headers=["y"], rows=[[2]], name="乙")])
        dst = self.dir / "a.csv"
        convert_file(src, dst, sheet="乙")
        self.assertEqual(read_csv(dst).headers, ["y"])

    def test_xlsx_to_xlsx_copies_all_sheets(self):
        src = self.dir / "a.xlsx"
        write_workbook(src, [Table(headers=["x"], rows=[[1]], name="甲"),
                             Table(headers=["y"], rows=[[2]], name="乙")])
        dst = self.dir / "b.xlsx"
        convert_file(src, dst)
        from excel_workbook_automation.xlsx_reader import list_sheets
        self.assertEqual(list_sheets(dst), ["甲", "乙"])

    def test_unsupported_input(self):
        with self.assertRaises(WorkbookError):
            convert_file(self.dir / "a.txt", self.dir / "a.csv")

    def test_unsupported_output(self):
        src = self.dir / "a.csv"
        src.write_text("a\n1\n", encoding="utf-8")
        with self.assertRaises(WorkbookError):
            convert_file(src, self.dir / "a.json")

    def test_load_table_dispatch(self):
        path = self.dir / "a.csv"
        path.write_text("a\n1\n", encoding="utf-8")
        self.assertEqual(load_table(path).headers, ["a"])
        with self.assertRaises(WorkbookError):
            load_table(self.dir / "a.docx")

    def test_csv_sheet_selection_rejected(self):
        path = self.dir / "a.csv"
        path.write_text("a\n1\n", encoding="utf-8")
        with self.assertRaises(WorkbookError):
            load_table(path, sheet="某表")

    def test_save_table_bad_extension(self):
        with self.assertRaises(WorkbookError):
            save_table(self.dir / "a.txt", Table(headers=["a"], rows=[]))


class TestBatch(ConvertBase):
    def _make_folder(self):
        folder = self.dir / "in"
        folder.mkdir()
        write_workbook(folder / "one.xlsx", [Table(headers=["a"], rows=[[1], [2]])])
        (folder / "two.csv").write_text("b\nx\ny\nz\n", encoding="utf-8")
        (folder / "broken.xlsx").write_bytes(b"not a zip")
        (folder / "ignored.txt").write_text("ignore me", encoding="utf-8")
        return folder

    def test_batch_processes_and_reports_bad_file(self):
        folder = self._make_folder()
        summary = process_folder(folder, self.dir / "out")
        self.assertEqual(summary.total, 3)
        self.assertEqual(summary.succeeded, 2)
        self.assertEqual(summary.failed, 1)
        by_name = {r.file: r for r in summary.results}
        self.assertFalse(by_name["broken.xlsx"].ok)
        self.assertIn("XLSX", by_name["broken.xlsx"].error)
        self.assertTrue((self.dir / "out" / "one.csv").exists())
        self.assertTrue((self.dir / "out" / "two.csv").exists())

    def test_batch_summary_json_written(self):
        folder = self._make_folder()
        process_folder(folder, self.dir / "out")
        data = json.loads((self.dir / "out" / "summary.json").read_text(encoding="utf-8"))
        self.assertEqual(data["total"], 3)
        ok_file = next(f for f in data["files"] if f["file"] == "one.xlsx")
        self.assertEqual(ok_file["rows"], 2)
        self.assertIn("validation", ok_file)

    def test_batch_missing_folder(self):
        with self.assertRaises(WorkbookError):
            process_folder(self.dir / "nope", self.dir / "out")

    def test_batch_not_a_folder(self):
        path = self.dir / "file.csv"
        path.write_text("a\n1\n", encoding="utf-8")
        with self.assertRaises(WorkbookError):
            process_folder(path, self.dir / "out")

    def test_batch_empty_folder(self):
        folder = self.dir / "empty"
        folder.mkdir()
        summary = process_folder(folder, self.dir / "out")
        self.assertEqual(summary.total, 0)
        self.assertEqual(summary.failed, 0)

    def test_batch_render_text(self):
        folder = self._make_folder()
        text = process_folder(folder, self.dir / "out").render_text()
        self.assertIn("成功 2", text)
        self.assertIn("FAIL broken.xlsx", text)


if __name__ == "__main__":
    unittest.main()
