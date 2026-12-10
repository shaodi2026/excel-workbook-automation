"""Tests for merge/split/pivot/fill/validate, incl. randomized oracles."""

import random
import unittest

from excel_workbook_automation.models import Table, WorkbookError, to_number
from excel_workbook_automation.transform import (
    fill_template,
    infer_value_type,
    merge_tables,
    pivot,
    split_by_column,
    validate_table,
)


def naive_merge(tables):
    """Brute-force oracle: union headers, align by name lookup per row."""
    headers = []
    for t in tables:
        for h in t.headers:
            if h not in headers:
                headers.append(h)
    rows = []
    for t in tables:
        for row in t.rows:
            record = dict(zip(t.headers, row))
            rows.append([record.get(h) for h in headers])
    return headers, rows


def naive_pivot(table, keys, values, aggs):
    """Brute-force oracle: plain dict grouping, spec semantics re-derived."""
    groups = {}
    for row in table.rows:
        record = dict(zip(table.headers, row))
        key = tuple(record[k] for k in keys)
        groups.setdefault(key, []).append(record)
    out = {}
    for key, records in groups.items():
        aggs_out = {}
        for v in values:
            cells = [r[v] for r in records]
            nums = [n for n in (to_number(c) for c in cells) if n is not None]
            for agg in aggs:
                if agg == "count":
                    aggs_out[f"{v}_{agg}"] = sum(1 for c in cells if c is not None and c != "")
                elif not nums:
                    aggs_out[f"{v}_{agg}"] = None
                elif agg == "sum":
                    aggs_out[f"{v}_{agg}"] = sum(nums)
                elif agg == "avg":
                    aggs_out[f"{v}_{agg}"] = sum(nums) / len(nums)
                elif agg == "min":
                    aggs_out[f"{v}_{agg}"] = min(nums)
                elif agg == "max":
                    aggs_out[f"{v}_{agg}"] = max(nums)
        out[key] = aggs_out
    return out


class TestMerge(unittest.TestCase):
    def test_same_headers_concat(self):
        a = Table(headers=["x"], rows=[[1], [2]])
        b = Table(headers=["x"], rows=[[3]])
        merged = merge_tables([a, b])
        self.assertEqual(merged.rows, [[1], [2], [3]])

    def test_header_union_first_seen_order(self):
        a = Table(headers=["b", "a"], rows=[[1, 2]])
        b = Table(headers=["c", "a"], rows=[[3, 4]])
        merged = merge_tables([a, b])
        self.assertEqual(merged.headers, ["b", "a", "c"])
        self.assertEqual(merged.rows, [[1, 2, None], [None, 4, 3]])

    def test_single_table(self):
        merged = merge_tables([Table(headers=["a"], rows=[[1]])])
        self.assertEqual(merged.rows, [[1]])

    def test_no_tables_raises(self):
        with self.assertRaises(WorkbookError):
            merge_tables([])

    def test_dedupe_keeps_first(self):
        a = Table(headers=["id", "v"], rows=[[1, "first"], [2, "x"], [1, "second"]])
        merged = merge_tables([a], dedupe_keys=["id"])
        self.assertEqual(merged.rows, [[1, "first"], [2, "x"]])

    def test_dedupe_multi_key(self):
        a = Table(headers=["k1", "k2", "v"], rows=[[1, "a", 1], [1, "a", 2], [1, "b", 3]])
        merged = merge_tables([a], dedupe_keys=["k1", "k2"])
        self.assertEqual(len(merged.rows), 2)

    def test_dedupe_distinguishes_int_and_str(self):
        a = Table(headers=["id"], rows=[[1], ["1"]])
        merged = merge_tables([a], dedupe_keys=["id"])
        self.assertEqual(len(merged.rows), 2)

    def test_dedupe_unknown_column_raises(self):
        with self.assertRaises(WorkbookError):
            merge_tables([Table(headers=["a"], rows=[[1]])], dedupe_keys=["不存在"])

    def test_merge_randomized_oracle(self):
        rng = random.Random(777)
        for trial in range(40):
            tables = []
            for _ in range(rng.randint(1, 4)):
                cols = rng.sample(["a", "b", "c", "d", "e"], rng.randint(1, 4))
                rows = [[rng.choice([1, 2, "x", None, 3.5]) for _ in cols]
                        for _ in range(rng.randint(0, 6))]
                tables.append(Table(headers=cols, rows=rows))
            merged = merge_tables(tables)
            exp_headers, exp_rows = naive_merge(tables)
            self.assertEqual(merged.headers, exp_headers, f"trial {trial}")
            self.assertEqual(merged.rows, exp_rows, f"trial {trial}")


class TestSplit(unittest.TestCase):
    def test_basic_split(self):
        table = Table(headers=["区域", "值"], rows=[["华东", 1], ["华北", 2], ["华东", 3]])
        parts = split_by_column(table, "区域")
        self.assertEqual([p.name for p in parts], ["华东", "华北"])
        self.assertEqual(parts[0].rows, [["华东", 1], ["华东", 3]])

    def test_none_goes_to_empty_sheet(self):
        table = Table(headers=["区域"], rows=[[None], ["华东"], [""]])
        parts = split_by_column(table, "区域")
        names = {p.name: p.n_rows for p in parts}
        self.assertEqual(names["(空)"], 2)
        self.assertEqual(names["华东"], 1)

    def test_first_seen_order(self):
        table = Table(headers=["k"], rows=[["b"], ["a"], ["b"]])
        self.assertEqual([p.name for p in split_by_column(table, "k")], ["b", "a"])

    def test_unknown_column_raises(self):
        with self.assertRaises(WorkbookError):
            split_by_column(Table(headers=["a"], rows=[]), "不存在")

    def test_split_preserves_all_rows(self):
        rng = random.Random(5)
        rows = [[rng.choice(["x", "y", None]), i] for i in range(50)]
        table = Table(headers=["k", "i"], rows=rows)
        parts = split_by_column(table, "k")
        self.assertEqual(sum(p.n_rows for p in parts), 50)

    def test_split_headers_kept(self):
        table = Table(headers=["k", "v"], rows=[[1, 2]])
        parts = split_by_column(table, "k")
        self.assertEqual(parts[0].headers, ["k", "v"])
        self.assertEqual(parts[0].name, "1")


class TestPivot(unittest.TestCase):
    def setUp(self):
        self.table = Table(
            headers=["区域", "产品", "销售额", "数量"],
            rows=[
                ["华东", "A", 100, 2],
                ["华东", "A", 50, 1],
                ["华北", "A", 30, 3],
                ["华东", "B", 20, 4],
            ],
        )

    def test_sum_single_key(self):
        result = pivot(self.table, ["区域"], ["销售额"], ["sum"])
        self.assertEqual(result.headers, ["区域", "销售额_sum"])
        self.assertEqual(result.rows, [["华东", 170.0], ["华北", 30.0]])

    def test_multi_key(self):
        result = pivot(self.table, ["区域", "产品"], ["销售额"], ["sum"])
        self.assertEqual(result.rows, [["华东", "A", 150.0], ["华东", "B", 20.0], ["华北", "A", 30.0]])

    def test_all_aggs(self):
        result = pivot(self.table, ["区域"], ["销售额"], ["sum", "count", "avg", "min", "max"])
        east = result.rows[0]
        self.assertEqual(east, ["华东", 170.0, 3, 170.0 / 3, 20.0, 100.0])

    def test_count_counts_nonempty(self):
        table = Table(headers=["g", "v"], rows=[["a", 1], ["a", None], ["a", "text"], ["a", ""]])
        result = pivot(table, ["g"], ["v"], ["count"])
        self.assertEqual(result.rows, [["a", 2]])

    def test_numeric_string_coercion(self):
        table = Table(headers=["g", "v"], rows=[["a", "10"], ["a", "2.5"], ["a", "abc"]])
        result = pivot(table, ["g"], ["v"], ["sum", "avg"])
        self.assertEqual(result.rows, [["a", 12.5, 6.25]])

    def test_no_numeric_yields_none(self):
        table = Table(headers=["g", "v"], rows=[["a", "x"], ["a", None]])
        result = pivot(table, ["g"], ["v"], ["sum", "avg", "min", "max", "count"])
        self.assertEqual(result.rows, [["a", None, None, None, None, 1]])

    def test_bool_not_numeric(self):
        table = Table(headers=["g", "v"], rows=[["a", True], ["a", 5]])
        result = pivot(table, ["g"], ["v"], ["sum", "count"])
        self.assertEqual(result.rows, [["a", 5.0, 2]])

    def test_sorted_output(self):
        table = Table(headers=["g", "v"], rows=[["b", 1], ["a", 1], [None, 1], [2, 1]])
        result = pivot(table, ["g"], ["v"], ["sum"])
        self.assertEqual([r[0] for r in result.rows], [None, 2, "a", "b"])

    def test_multiple_values(self):
        result = pivot(self.table, ["区域"], ["销售额", "数量"], ["sum"])
        self.assertEqual(result.headers, ["区域", "销售额_sum", "数量_sum"])
        self.assertEqual(result.rows[0], ["华东", 170.0, 7.0])

    def test_unknown_key_raises(self):
        with self.assertRaises(WorkbookError):
            pivot(self.table, ["不存在"], ["销售额"])

    def test_unknown_value_raises(self):
        with self.assertRaises(WorkbookError):
            pivot(self.table, ["区域"], ["不存在"])

    def test_unknown_agg_raises(self):
        with self.assertRaises(WorkbookError):
            pivot(self.table, ["区域"], ["销售额"], ["median"])

    def test_empty_keys_raises(self):
        with self.assertRaises(WorkbookError):
            pivot(self.table, [], ["销售额"])

    def test_empty_values_raises(self):
        with self.assertRaises(WorkbookError):
            pivot(self.table, ["区域"], [])

    def test_empty_table(self):
        result = pivot(Table(headers=["g", "v"], rows=[]), ["g"], ["v"], ["sum"])
        self.assertEqual(result.rows, [])

    def test_pivot_randomized_oracle(self):
        rng = random.Random(20261210)
        for trial in range(40):
            rows = []
            for _ in range(rng.randint(0, 40)):
                rows.append([
                    rng.choice(["华东", "华北", "华南", None]),
                    rng.choice(["A", "B"]),
                    rng.choice([10, 2.5, "7", None, "n/a", 0, True]),
                    rng.choice([1, 2, 3, None]),
                ])
            table = Table(headers=["区域", "产品", "销售额", "数量"], rows=rows)
            aggs = ["sum", "count", "avg", "min", "max"]
            result = pivot(table, ["区域", "产品"], ["销售额", "数量"], aggs)
            oracle = naive_pivot(table, ["区域", "产品"], ["销售额", "数量"], aggs)
            self.assertEqual(result.n_rows, len(oracle), f"trial {trial}")
            for row in result.rows:
                key = (row[0], row[1])
                self.assertIn(key, oracle)
                for offset, header in enumerate(result.headers[2:], start=2):
                    expected = oracle[key][header]
                    actual = row[offset]
                    if expected is None:
                        self.assertIsNone(actual, f"trial {trial} {header}")
                    else:
                        self.assertAlmostEqual(actual, expected, places=9,
                                               msg=f"trial {trial} {header}")


class TestFill(unittest.TestCase):
    def test_basic_replace(self):
        table = Table(headers=["内容"], rows=[["你好 {{name}}"]])
        filled, report = fill_template(table, {"name": "张三"})
        self.assertEqual(filled.rows, [["你好 张三"]])
        self.assertEqual(report.replaced, 1)
        self.assertEqual(report.cells_changed, 1)
        self.assertEqual(report.missing_keys, [])

    def test_multiple_placeholders_one_cell(self):
        table = Table(headers=["c"], rows=[["{{a}} 和 {{b}} 和 {{a}}"]])
        filled, report = fill_template(table, {"a": "甲", "b": "乙"})
        self.assertEqual(filled.rows, [["甲 和 乙 和 甲"]])
        self.assertEqual(report.replaced, 3)

    def test_missing_key_reported_and_kept(self):
        table = Table(headers=["c"], rows=[["{{有}} {{无}}"]])
        filled, report = fill_template(table, {"有": "1"})
        self.assertEqual(filled.rows, [["1 {{无}}"]])
        self.assertEqual(report.missing_keys, ["无"])

    def test_strict_raises(self):
        table = Table(headers=["c"], rows=[["{{无}}"]])
        with self.assertRaises(WorkbookError):
            fill_template(table, {}, strict=True)

    def test_non_string_cells_untouched(self):
        table = Table(headers=["a", "b"], rows=[[42, None], [True, "{{x}}"]])
        filled, _ = fill_template(table, {"x": "y"})
        self.assertEqual(filled.rows, [[42, None], [True, "y"]])

    def test_whitespace_inside_braces(self):
        table = Table(headers=["c"], rows=[["{{  name  }}"]])
        filled, _ = fill_template(table, {"name": "李四"})
        self.assertEqual(filled.rows, [["李四"]])

    def test_numeric_mapping_value(self):
        table = Table(headers=["c"], rows=[["目标 {{n}} 万元"]])
        filled, _ = fill_template(table, {"n": 120})
        self.assertEqual(filled.rows, [["目标 120 万元"]])

    def test_original_not_modified(self):
        table = Table(headers=["c"], rows=[["{{x}}"]])
        fill_template(table, {"x": "y"})
        self.assertEqual(table.rows, [["{{x}}"]])

    def test_summary_text(self):
        table = Table(headers=["c"], rows=[["{{a}} {{b}}"]])
        _, report = fill_template(table, {"a": "1"})
        self.assertIn("替换 1 处", report.summary())
        self.assertIn("b", report.summary())


class TestValidate(unittest.TestCase):
    def test_type_inference_values(self):
        self.assertEqual(infer_value_type(3), "integer")
        self.assertEqual(infer_value_type(3.5), "number")
        self.assertEqual(infer_value_type(True), "boolean")
        self.assertEqual(infer_value_type("2026-12-10"), "date")
        self.assertEqual(infer_value_type("42"), "integer")
        self.assertEqual(infer_value_type("4.2"), "number")
        self.assertEqual(infer_value_type("hello"), "text")
        self.assertEqual(infer_value_type(None), "empty")
        self.assertEqual(infer_value_type("true"), "boolean")

    def test_column_types(self):
        table = Table(headers=["整数", "混合", "空列"],
                      rows=[[1, 1, None], [2, "x", None], [3, 2.5, None]])
        report = validate_table(table)
        types = {c.name: c.inferred_type for c in report.columns}
        self.assertEqual(types, {"整数": "integer", "混合": "mixed", "空列": "empty"})

    def test_int_plus_float_is_number(self):
        table = Table(headers=["v"], rows=[[1], [2.5]])
        self.assertEqual(validate_table(table).columns[0].inferred_type, "number")

    def test_missing_and_distinct(self):
        table = Table(headers=["v"], rows=[["a"], ["a"], [None], ["b"], [""]])
        col = validate_table(table).columns[0]
        self.assertEqual(col.missing, 2)
        self.assertEqual(col.distinct, 2)
        self.assertEqual(col.total, 5)

    def test_numeric_stats(self):
        table = Table(headers=["v"], rows=[[10], [20], ["30"], ["x"]])
        col = validate_table(table).columns[0]
        self.assertEqual(col.numeric_min, 10.0)
        self.assertEqual(col.numeric_max, 30.0)
        self.assertAlmostEqual(col.numeric_mean, 20.0)

    def test_no_numeric_stats_for_text(self):
        table = Table(headers=["v"], rows=[["a"], ["b"]])
        col = validate_table(table).columns[0]
        self.assertIsNone(col.numeric_mean)

    def test_empty_rows_counted(self):
        table = Table(headers=["a", "b"], rows=[[1, 2], [None, None], ["", None]])
        self.assertEqual(validate_table(table).empty_rows, 2)

    def test_duplicate_keys(self):
        table = Table(headers=["id", "v"], rows=[[1, "a"], [2, "b"], [1, "c"], [1, "d"]])
        report = validate_table(table, key_columns=["id"])
        self.assertEqual(report.duplicate_keys, [((1,), 3)])

    def test_no_duplicate_keys(self):
        table = Table(headers=["id"], rows=[[1], [2]])
        self.assertEqual(validate_table(table, key_columns=["id"]).duplicate_keys, [])

    def test_duplicate_unknown_key_raises(self):
        with self.assertRaises(WorkbookError):
            validate_table(Table(headers=["a"], rows=[]), key_columns=["不存在"])

    def test_render_text(self):
        table = Table(headers=["v"], rows=[[1], [2]], name="测试表")
        text = validate_table(table).render_text()
        self.assertIn("测试表", text)
        self.assertIn("2 行", text)

    def test_render_markdown(self):
        table = Table(headers=["v"], rows=[[1]], name="T")
        md = validate_table(table, key_columns=["v"]).render_markdown()
        self.assertIn("# 校验报告：T", md)
        self.assertIn("| v | integer |", md)

    def test_to_dict(self):
        table = Table(headers=["v"], rows=[[1], [1]], name="T")
        data = validate_table(table, key_columns=["v"]).to_dict()
        self.assertEqual(data["rows"], 2)
        self.assertEqual(data["duplicate_keys"], [{"key": ["1"], "count": 2}])


if __name__ == "__main__":
    unittest.main()
