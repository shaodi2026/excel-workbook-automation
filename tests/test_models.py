"""Tests for models: column utils, sheet names, serials, Table, helpers."""

import unittest
from datetime import date, datetime

from excel_workbook_automation.models import (
    Table,
    WorkbookError,
    cell_ref,
    col_index_to_letter,
    col_letter_to_index,
    date_to_serial,
    dedupe_sheet_names,
    display_width,
    format_cell_text,
    is_empty,
    parse_cell_ref,
    sanitize_sheet_name,
    serial_to_date,
    serial_to_datetime,
    sort_key,
    to_number,
)


class TestColumnLetters(unittest.TestCase):
    def test_a_is_zero(self):
        self.assertEqual(col_letter_to_index("A"), 0)

    def test_z_is_25(self):
        self.assertEqual(col_letter_to_index("Z"), 25)

    def test_aa_is_26(self):
        self.assertEqual(col_letter_to_index("AA"), 26)

    def test_lowercase_letters(self):
        self.assertEqual(col_letter_to_index("ab"), 27)

    def test_index_to_letter_roundtrip(self):
        for i in range(0, 2000):
            self.assertEqual(col_letter_to_index(col_index_to_letter(i)), i)

    def test_index_to_letter_known(self):
        self.assertEqual(col_index_to_letter(0), "A")
        self.assertEqual(col_index_to_letter(25), "Z")
        self.assertEqual(col_index_to_letter(26), "AA")
        self.assertEqual(col_index_to_letter(701), "ZZ")

    def test_negative_index_raises(self):
        with self.assertRaises(WorkbookError):
            col_index_to_letter(-1)

    def test_empty_letters_raise(self):
        with self.assertRaises(WorkbookError):
            col_letter_to_index("")

    def test_nonalpha_letters_raise(self):
        with self.assertRaises(WorkbookError):
            col_letter_to_index("A1")

    def test_cell_ref(self):
        self.assertEqual(cell_ref(0, 0), "A1")
        self.assertEqual(cell_ref(9, 27), "AB10")

    def test_parse_cell_ref(self):
        self.assertEqual(parse_cell_ref("A1"), (0, 0))
        self.assertEqual(parse_cell_ref("AB10"), (9, 27))

    def test_parse_cell_ref_roundtrip(self):
        for row, col in [(0, 0), (5, 3), (100, 60), (999, 701)]:
            self.assertEqual(parse_cell_ref(cell_ref(row, col)), (row, col))

    def test_parse_bad_ref_raises(self):
        with self.assertRaises(WorkbookError):
            parse_cell_ref("1A")


class TestSheetNames(unittest.TestCase):
    def test_plain_name_kept(self):
        self.assertEqual(sanitize_sheet_name("销售明细"), "销售明细")

    def test_invalid_chars_replaced(self):
        self.assertEqual(sanitize_sheet_name("a[b]c:d*e?f/g\\h"), "a_b_c_d_e_f_g_h")

    def test_empty_falls_back(self):
        self.assertEqual(sanitize_sheet_name(""), "Sheet")
        self.assertEqual(sanitize_sheet_name("   "), "Sheet")

    def test_truncated_to_31(self):
        self.assertEqual(len(sanitize_sheet_name("x" * 40)), 31)

    def test_apostrophes_stripped(self):
        self.assertEqual(sanitize_sheet_name("'abc'"), "abc")

    def test_dedupe_suffixes(self):
        self.assertEqual(dedupe_sheet_names(["A", "A", "A"]), ["A", "A (2)", "A (3)"])

    def test_dedupe_case_insensitive(self):
        self.assertEqual(dedupe_sheet_names(["Data", "data"]), ["Data", "data (2)"])

    def test_dedupe_after_sanitize(self):
        result = dedupe_sheet_names(["a/b", "a:b"])
        self.assertEqual(result, ["a_b", "a_b (2)"])

    def test_dedupe_long_names_fit(self):
        result = dedupe_sheet_names(["x" * 31, "x" * 31])
        self.assertTrue(all(len(n) <= 31 for n in result))
        self.assertNotEqual(result[0], result[1])


class TestSerials(unittest.TestCase):
    def test_known_serial(self):
        # 2026-12-10 is Excel serial 46366.
        self.assertEqual(date_to_serial(date(2026, 12, 10)), 46366.0)

    def test_date_roundtrip(self):
        for d in [date(1900, 3, 1), date(2000, 1, 1), date(2026, 12, 10), date(2099, 12, 31)]:
            self.assertEqual(serial_to_date(date_to_serial(d)), d)

    def test_datetime_roundtrip(self):
        moment = datetime(2026, 12, 10, 8, 30, 15)
        self.assertEqual(serial_to_datetime(date_to_serial(moment)), moment)

    def test_datetime_midnight(self):
        moment = datetime(2026, 1, 1, 0, 0, 0)
        self.assertEqual(serial_to_datetime(date_to_serial(moment)), moment)

    def test_negative_serial_raises(self):
        with self.assertRaises(WorkbookError):
            serial_to_datetime(-1)

    def test_non_date_raises(self):
        with self.assertRaises(WorkbookError):
            date_to_serial("2026-12-10")


class TestValueHelpers(unittest.TestCase):
    def test_is_empty(self):
        self.assertTrue(is_empty(None))
        self.assertTrue(is_empty(""))
        self.assertFalse(is_empty(0))
        self.assertFalse(is_empty(False))
        self.assertFalse(is_empty("x"))

    def test_to_number_int_float(self):
        self.assertEqual(to_number(3), 3.0)
        self.assertEqual(to_number(2.5), 2.5)

    def test_to_number_string(self):
        self.assertEqual(to_number(" 42 "), 42.0)
        self.assertEqual(to_number("-1.5e2"), -150.0)

    def test_to_number_thousands(self):
        self.assertEqual(to_number("1,234.5"), 1234.5)

    def test_to_number_percent(self):
        self.assertAlmostEqual(to_number("12.5%"), 0.125)

    def test_to_number_rejects(self):
        for value in [None, True, False, "abc", "", date(2026, 1, 1), "1.2.3"]:
            self.assertIsNone(to_number(value), value)

    def test_display_width_ascii(self):
        self.assertEqual(display_width("abc"), 3)

    def test_display_width_cjk(self):
        self.assertEqual(display_width("中文"), 4)
        self.assertEqual(display_width("a中b"), 4)

    def test_format_cell_text(self):
        self.assertEqual(format_cell_text(None), "")
        self.assertEqual(format_cell_text(True), "TRUE")
        self.assertEqual(format_cell_text(False), "FALSE")
        self.assertEqual(format_cell_text(3.0), "3")
        self.assertEqual(format_cell_text(3.5), "3.5")
        self.assertEqual(format_cell_text(date(2026, 12, 10)), "2026-12-10")

    def test_sort_key_order(self):
        values = ["b", 2, None, True, 1.5, "a", False]
        self.assertEqual(sorted(values, key=sort_key), [None, False, True, 1.5, 2, "a", "b"])


class TestTable(unittest.TestCase):
    def test_shape(self):
        table = Table(headers=["a", "b"], rows=[[1, 2], [3, 4]])
        self.assertEqual((table.n_rows, table.n_cols), (2, 2))
        self.assertEqual(len(table), 2)

    def test_short_rows_padded(self):
        table = Table(headers=["a", "b", "c"], rows=[[1]])
        self.assertEqual(table.rows, [[1, None, None]])

    def test_long_rows_truncated(self):
        table = Table(headers=["a"], rows=[[1, 2, 3]])
        self.assertEqual(table.rows, [[1]])

    def test_column_index(self):
        table = Table(headers=["区域", "销售额"], rows=[])
        self.assertEqual(table.column_index("销售额"), 1)

    def test_unknown_column_raises_with_listing(self):
        table = Table(headers=["区域"], rows=[])
        with self.assertRaises(WorkbookError) as ctx:
            table.column_index("不存在")
        self.assertIn("区域", str(ctx.exception))

    def test_column_values(self):
        table = Table(headers=["a"], rows=[[1], [2], [3]])
        self.assertEqual(table.column("a"), [1, 2, 3])

    def test_column_by_index_bounds(self):
        table = Table(headers=["a"], rows=[[1]])
        with self.assertRaises(WorkbookError):
            table.column_by_index(5)

    def test_add_row(self):
        table = Table(headers=["a", "b"], rows=[])
        table.add_row([1])
        self.assertEqual(table.rows, [[1, None]])

    def test_row_dict(self):
        table = Table(headers=["a", "b"], rows=[[1, "x"]])
        self.assertEqual(table.row_dict(0), {"a": 1, "b": "x"})

    def test_row_dict_bounds(self):
        table = Table(headers=["a"], rows=[])
        with self.assertRaises(WorkbookError):
            table.row_dict(0)

    def test_from_records_union_headers(self):
        table = Table.from_records([{"a": 1}, {"b": 2, "a": 3}])
        self.assertEqual(table.headers, ["a", "b"])
        self.assertEqual(table.rows, [[1, None], [3, 2]])

    def test_to_records(self):
        table = Table(headers=["a"], rows=[[1], [2]])
        self.assertEqual(table.to_records(), [{"a": 1}, {"a": 2}])

    def test_copy_is_independent(self):
        table = Table(headers=["a"], rows=[[1]])
        clone = table.copy()
        clone.rows[0][0] = 99
        self.assertEqual(table.rows[0][0], 1)

    def test_select_columns(self):
        table = Table(headers=["a", "b", "c"], rows=[[1, 2, 3]])
        selected = table.select_columns(["c", "a"])
        self.assertEqual(selected.headers, ["c", "a"])
        self.assertEqual(selected.rows, [[3, 1]])

    def test_headers_none_becomes_empty_string(self):
        table = Table(headers=[None, "b"], rows=[])
        self.assertEqual(table.headers, ["", "b"])


if __name__ == "__main__":
    unittest.main()
