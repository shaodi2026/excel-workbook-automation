"""Tests for the XLSX writer/reader: roundtrips, formats, corruption."""

import random
import tempfile
import unittest
import zipfile
from datetime import date, datetime
from pathlib import Path

from excel_workbook_automation.models import Table, WorkbookError
from excel_workbook_automation.xlsx_reader import (
    is_date_format,
    list_sheets,
    read_sheet,
    read_workbook,
)
from excel_workbook_automation.xlsx_writer import compute_column_widths, write_workbook


class RoundtripBase(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def roundtrip(self, tables):
        path = self.dir / "book.xlsx"
        write_workbook(path, tables)
        return read_workbook(path)


class TestRoundtrip(RoundtripBase):
    def test_basic_types(self):
        table = Table(headers=["文本", "整数", "浮点", "布尔", "空"],
                      rows=[["你好", 42, 3.14, True, None], ["world", -7, 0.5, False, None]])
        (loaded,) = self.roundtrip([table])
        self.assertEqual(loaded.headers, table.headers)
        self.assertEqual(loaded.rows[0], ["你好", 42, 3.14, True, None])
        self.assertEqual(loaded.rows[1], ["world", -7, 0.5, False, None])

    def test_int_stays_int_float_stays_float(self):
        table = Table(headers=["a", "b"], rows=[[5, 5.0]])
        (loaded,) = self.roundtrip([table])
        self.assertIsInstance(loaded.rows[0][0], int)
        self.assertIsInstance(loaded.rows[0][1], float)

    def test_chinese_and_special_chars(self):
        table = Table(headers=["说明"], rows=[["含<标签>&\"引号\"与'单引号'"], ["emoji 测试 ✓"]])
        (loaded,) = self.roundtrip([table])
        self.assertEqual(loaded.rows[0][0], "含<标签>&\"引号\"与'单引号'")
        self.assertEqual(loaded.rows[1][0], "emoji 测试 ✓")

    def test_whitespace_preserved(self):
        table = Table(headers=["a"], rows=[["  前后空格  "]])
        (loaded,) = self.roundtrip([table])
        self.assertEqual(loaded.rows[0][0], "  前后空格  ")

    def test_empty_string_becomes_none(self):
        table = Table(headers=["a", "b"], rows=[["", "x"]])
        (loaded,) = self.roundtrip([table])
        self.assertIsNone(loaded.rows[0][0])

    def test_gaps_become_none(self):
        table = Table(headers=["a", "b", "c"], rows=[[1, None, 3], [None, None, None]])
        (loaded,) = self.roundtrip([table])
        self.assertEqual(loaded.rows, [[1, None, 3], [None, None, None]])

    def test_multiple_sheets(self):
        tables = [Table(headers=["a"], rows=[[1]], name="第一"),
                  Table(headers=["b"], rows=[[2]], name="第二")]
        loaded = self.roundtrip(tables)
        self.assertEqual([t.name for t in loaded], ["第一", "第二"])
        self.assertEqual(loaded[1].rows, [[2]])

    def test_sheet_name_sanitized_on_write(self):
        table = Table(headers=["a"], rows=[[1]], name="非法/名称:测试")
        path = self.dir / "book.xlsx"
        write_workbook(path, [table])
        self.assertEqual(list_sheets(path), ["非法_名称_测试"])

    def test_duplicate_sheet_names_deduped(self):
        tables = [Table(headers=["a"], rows=[[1]], name="数据"),
                  Table(headers=["a"], rows=[[2]], name="数据")]
        path = self.dir / "book.xlsx"
        write_workbook(path, tables)
        self.assertEqual(list_sheets(path), ["数据", "数据 (2)"])

    def test_long_sheet_name_truncated(self):
        table = Table(headers=["a"], rows=[[1]], name="长" * 40)
        path = self.dir / "book.xlsx"
        write_workbook(path, [table])
        self.assertEqual(len(list_sheets(path)[0]), 31)

    def test_header_only_table(self):
        table = Table(headers=["a", "b"], rows=[])
        (loaded,) = self.roundtrip([table])
        self.assertEqual(loaded.headers, ["a", "b"])
        self.assertEqual(loaded.rows, [])

    def test_empty_table(self):
        table = Table(headers=[], rows=[])
        (loaded,) = self.roundtrip([table])
        self.assertEqual(loaded.headers, [])
        self.assertEqual(loaded.rows, [])

    def test_date_cells_become_iso_strings(self):
        table = Table(headers=["日期"], rows=[[date(2026, 12, 10)], [date(2000, 2, 29)]])
        (loaded,) = self.roundtrip([table])
        self.assertEqual(loaded.rows, [["2026-12-10"], ["2000-02-29"]])

    def test_datetime_cells_become_iso_strings(self):
        table = Table(headers=["时刻"], rows=[[datetime(2026, 12, 10, 8, 30, 0)]])
        (loaded,) = self.roundtrip([table])
        self.assertEqual(loaded.rows, [["2026-12-10T08:30:00"]])

    def test_large_numbers(self):
        table = Table(headers=["a"], rows=[[1234567890123], [1e15], [-0.001]])
        (loaded,) = self.roundtrip([table])
        self.assertEqual(loaded.rows[0][0], 1234567890123)
        self.assertEqual(loaded.rows[1][0], 1e15)
        self.assertAlmostEqual(loaded.rows[2][0], -0.001)

    def test_random_roundtrip(self):
        rng = random.Random(20261210)
        pool = [None, True, False, 0, 1, -3, 2.5, 0.1, "文本", "hello", "", "2026年", 99999]
        for trial in range(30):
            n_cols = rng.randint(1, 6)
            n_rows = rng.randint(0, 12)
            headers = [f"列{i}" for i in range(n_cols)]
            rows = [[rng.choice(pool) for _ in range(n_cols)] for _ in range(n_rows)]
            table = Table(headers=headers, rows=rows, name=f"S{trial}")
            (loaded,) = self.roundtrip([table])
            self.assertEqual(loaded.headers, headers)
            expected = [[None if v == "" else v for v in row] for row in rows]
            self.assertEqual(loaded.rows, expected, f"trial {trial}")

    def test_random_roundtrip_with_dates(self):
        rng = random.Random(42)
        rows = []
        for _ in range(20):
            d = date(2020 + rng.randint(0, 6), rng.randint(1, 12), rng.randint(1, 28))
            rows.append([d, rng.randint(0, 1000)])
        table = Table(headers=["日期", "值"], rows=rows)
        (loaded,) = self.roundtrip([table])
        self.assertEqual(loaded.rows, [[d.isoformat(), v] for d, v in rows])


class TestWriterStructure(RoundtripBase):
    def _parts(self, tables):
        path = self.dir / "book.xlsx"
        write_workbook(path, tables)
        with zipfile.ZipFile(path) as zf:
            return {name: zf.read(name).decode("utf-8") for name in zf.namelist()}

    def test_shared_strings_deduped(self):
        table = Table(headers=["区域"], rows=[["华东"], ["华东"], ["华北"], ["华东"]])
        parts = self._parts([table])
        sst = parts["xl/sharedStrings.xml"]
        self.assertIn('uniqueCount="3"', sst)  # header + 华东 + 华北
        self.assertIn('count="5"', sst)

    def test_freeze_panes_present(self):
        parts = self._parts([Table(headers=["a"], rows=[[1]])])
        self.assertIn('state="frozen"', parts["xl/worksheets/sheet1.xml"])
        self.assertIn('ySplit="1"', parts["xl/worksheets/sheet1.xml"])

    def test_bold_header_style(self):
        parts = self._parts([Table(headers=["a"], rows=[[1]])])
        self.assertIn("<b/>", parts["xl/styles.xml"])

    def test_number_formats_written(self):
        table = Table(headers=["金额", "占比"], rows=[[1.5, 0.25]],
                      col_formats={0: "#,##0.00", 1: "0.0%"})
        parts = self._parts([table])
        self.assertIn('formatCode="#,##0.00"', parts["xl/styles.xml"])
        self.assertIn('formatCode="0.0%"', parts["xl/styles.xml"])

    def test_column_widths_written(self):
        parts = self._parts([Table(headers=["很长的表头文字"], rows=[["x"]])])
        self.assertIn("customWidth", parts["xl/worksheets/sheet1.xml"])

    def test_width_auto_from_content(self):
        table = Table(headers=["a"], rows=[["x" * 20]])
        self.assertEqual(compute_column_widths(table), [22.0])

    def test_width_capped_at_50(self):
        table = Table(headers=["a"], rows=[["x" * 200]])
        self.assertEqual(compute_column_widths(table), [50.0])

    def test_width_minimum_8(self):
        table = Table(headers=["a"], rows=[[1]])
        self.assertEqual(compute_column_widths(table), [8.0])

    def test_width_explicit_override(self):
        table = Table(headers=["a"], rows=[["x" * 30]], col_widths={0: 12.5})
        self.assertEqual(compute_column_widths(table), [12.5])

    def test_width_cjk_double(self):
        table = Table(headers=["中文表头"], rows=[["值"]])
        self.assertEqual(compute_column_widths(table), [10.0])  # 4 chars * 2 + 2

    def test_no_tables_raises(self):
        with self.assertRaises(WorkbookError):
            write_workbook(self.dir / "x.xlsx", [])

    def test_parent_dirs_created(self):
        path = self.dir / "deep" / "nested" / "book.xlsx"
        write_workbook(path, [Table(headers=["a"], rows=[[1]])])
        self.assertTrue(path.exists())


class TestReaderSelection(RoundtripBase):
    def setUp(self):
        super().setUp()
        self.path = self.dir / "book.xlsx"
        write_workbook(self.path, [
            Table(headers=["a"], rows=[[1]], name="甲"),
            Table(headers=["b"], rows=[[2]], name="乙"),
        ])

    def test_list_sheets(self):
        self.assertEqual(list_sheets(self.path), ["甲", "乙"])

    def test_read_by_name(self):
        self.assertEqual(read_sheet(self.path, "乙").rows, [[2]])

    def test_read_by_index(self):
        self.assertEqual(read_sheet(self.path, 0).rows, [[1]])

    def test_read_default_first(self):
        self.assertEqual(read_sheet(self.path).name, "甲")

    def test_unknown_sheet_raises(self):
        with self.assertRaises(WorkbookError):
            read_sheet(self.path, "丙")

    def test_sheet_index_out_of_range(self):
        with self.assertRaises(WorkbookError):
            read_sheet(self.path, 5)


class TestReaderHandcrafted(RoundtripBase):
    """Hand-built XLSX parts covering reader branches our writer never emits."""

    def _build(self, sheet_xml, sst_xml=None, styles_xml=None):
        path = self.dir / "hand.xlsx"
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        pkg = "http://schemas.openxmlformats.org/package/2006/relationships"
        ct = "http://schemas.openxmlformats.org/package/2006/content-types"
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("[Content_Types].xml", f'<Types xmlns="{ct}"/>')
            zf.writestr("_rels/.rels",
                        f'<Relationships xmlns="{pkg}"><Relationship Id="rId1" '
                        f'Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
            zf.writestr("xl/workbook.xml",
                        f'<workbook xmlns="{main}" xmlns:r="{rel}"><sheets>'
                        f'<sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
            zf.writestr("xl/_rels/workbook.xml.rels",
                        f'<Relationships xmlns="{pkg}"><Relationship Id="rId1" '
                        f'Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
            zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
            if sst_xml is not None:
                zf.writestr("xl/sharedStrings.xml", sst_xml)
            if styles_xml is not None:
                zf.writestr("xl/styles.xml", styles_xml)
        return path

    def test_inline_str(self):
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        sheet = (f'<worksheet xmlns="{main}"><sheetData>'
                 f'<row r="1"><c r="A1" t="inlineStr"><is><t>表头</t></is></c></row>'
                 f'<row r="2"><c r="A2" t="inlineStr"><is><t>值</t></is></c></row>'
                 f'</sheetData></worksheet>')
        table = read_sheet(self._build(sheet))
        self.assertEqual(table.headers, ["表头"])
        self.assertEqual(table.rows, [["值"]])

    def test_rich_text_shared_strings(self):
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        sst = (f'<sst xmlns="{main}" count="2" uniqueCount="2">'
               f'<si><r><t>富</t></r><r><t>文本</t></r></si><si><t>普通</t></si></sst>')
        sheet = (f'<worksheet xmlns="{main}"><sheetData>'
                 f'<row r="1"><c r="A1" t="s"><v>0</v></c></row>'
                 f'<row r="2"><c r="A2" t="s"><v>1</v></c></row>'
                 f'</sheetData></worksheet>')
        table = read_sheet(self._build(sheet, sst_xml=sst))
        self.assertEqual(table.headers, ["富文本"])
        self.assertEqual(table.rows, [["普通"]])

    def test_str_and_error_types(self):
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        sheet = (f'<worksheet xmlns="{main}"><sheetData>'
                 f'<row r="1"><c r="A1" t="str"><v>公式结果</v></c><c r="B1" t="e"><v>#DIV/0!</v></c></row>'
                 f'<row r="2"><c r="A2"><v>7</v></c><c r="B2" t="b"><v>0</v></c></row>'
                 f'</sheetData></worksheet>')
        table = read_sheet(self._build(sheet))
        self.assertEqual(table.headers, ["公式结果", "#DIV/0!"])
        self.assertEqual(table.rows, [[7, False]])

    def test_builtin_date_format_id(self):
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        styles = (f'<styleSheet xmlns="{main}"><cellXfs count="2">'
                  f'<xf numFmtId="0"/><xf numFmtId="14" applyNumberFormat="1"/></cellXfs></styleSheet>')
        sheet = (f'<worksheet xmlns="{main}"><sheetData>'
                 f'<row r="1"><c r="A1" t="str"><v>日期</v></c></row>'
                 f'<row r="2"><c r="A2" s="1"><v>46366</v></c></row>'
                 f'</sheetData></worksheet>')
        table = read_sheet(self._build(sheet, styles_xml=styles))
        self.assertEqual(table.rows, [["2026-12-10"]])

    def test_sparse_cells(self):
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        sheet = (f'<worksheet xmlns="{main}"><sheetData>'
                 f'<row r="1"><c r="A1" t="str"><v>a</v></c><c r="C1" t="str"><v>c</v></c></row>'
                 f'<row r="3"><c r="B3"><v>9</v></c></row>'
                 f'</sheetData></worksheet>')
        table = read_sheet(self._build(sheet))
        self.assertEqual(table.headers, ["a", "", "c"])
        self.assertEqual(table.rows, [[None, None, None], [None, 9, None]])


class TestCorruption(RoundtripBase):
    def test_missing_file(self):
        with self.assertRaises(WorkbookError):
            read_workbook(self.dir / "nope.xlsx")

    def test_not_a_zip(self):
        path = self.dir / "bad.xlsx"
        path.write_bytes(b"this is not a zip file at all")
        with self.assertRaises(WorkbookError):
            read_workbook(path)

    def test_empty_file(self):
        path = self.dir / "empty.xlsx"
        path.write_bytes(b"")
        with self.assertRaises(WorkbookError):
            read_workbook(path)

    def test_missing_workbook_part(self):
        path = self.dir / "partial.xlsx"
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("random.txt", "hello")
        with self.assertRaises(WorkbookError):
            read_workbook(path)

    def test_malformed_xml(self):
        path = self.dir / "broken.xlsx"
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("xl/workbook.xml", "<workbook><unclosed>")
            zf.writestr("xl/_rels/workbook.xml.rels", "<Relationships/>")
        with self.assertRaises(WorkbookError):
            read_workbook(path)

    def test_shared_string_index_out_of_range(self):
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        pkg = "http://schemas.openxmlformats.org/package/2006/relationships"
        path = self.dir / "oob.xlsx"
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("xl/workbook.xml",
                        f'<workbook xmlns="{main}" xmlns:r="{rel}"><sheets>'
                        f'<sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
            zf.writestr("xl/_rels/workbook.xml.rels",
                        f'<Relationships xmlns="{pkg}"><Relationship Id="rId1" '
                        f'Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
            zf.writestr("xl/worksheets/sheet1.xml",
                        f'<worksheet xmlns="{main}"><sheetData>'
                        f'<row r="1"><c r="A1" t="s"><v>99</v></c></row></sheetData></worksheet>')
            zf.writestr("xl/sharedStrings.xml", f'<sst xmlns="{main}"><si><t>x</t></si></sst>')
        with self.assertRaises(WorkbookError):
            read_workbook(path)

    def test_is_date_format(self):
        self.assertTrue(is_date_format("yyyy-mm-dd"))
        self.assertTrue(is_date_format("yyyy-mm-dd hh:mm:ss"))
        self.assertTrue(is_date_format("m/d/yyyy"))
        self.assertFalse(is_date_format("0.00"))
        self.assertFalse(is_date_format("#,##0"))
        self.assertFalse(is_date_format("0.0%"))
        self.assertFalse(is_date_format("0.00E+00"))


if __name__ == "__main__":
    unittest.main()
