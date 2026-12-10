"""CLI tests: every subcommand plus error paths (no tracebacks)."""

import io
import json
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

from excel_workbook_automation.cli import main
from excel_workbook_automation.xlsx_reader import list_sheets, read_sheet
from excel_workbook_automation.xlsx_writer import write_workbook
from excel_workbook_automation.models import Table


class CliBase(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def run_cli(self, argv):
        out, err = io.StringIO(), io.StringIO()
        with redirect_stdout(out), redirect_stderr(err):
            code = main(argv)
        return code, out.getvalue(), err.getvalue()

    def sample(self):
        code, _, _ = self.run_cli(["sample", "--out-dir", str(self.dir / "s")])
        self.assertEqual(code, 0)
        return self.dir / "s" / "sales.xlsx", self.dir / "s" / "sales.csv"


class TestSampleAndConvert(CliBase):
    def test_sample_creates_files(self):
        xlsx, csv_path = self.sample()
        self.assertTrue(xlsx.exists())
        self.assertTrue(csv_path.exists())
        self.assertEqual(list_sheets(xlsx), ["销售明细", "通知模板"])

    def test_sample_output_mentions_sheets(self):
        _, out, _ = self.run_cli(["sample", "--out-dir", str(self.dir / "s")])
        self.assertIn("销售明细（12 行）", out)

    def test_convert_xlsx_to_csv(self):
        xlsx, _ = self.sample()
        dst = self.dir / "out.csv"
        code, out, _ = self.run_cli(["convert", str(xlsx), str(dst)])
        self.assertEqual(code, 0)
        self.assertIn("12 行 × 8 列", out)
        self.assertTrue(dst.exists())

    def test_convert_csv_to_xlsx_coerce(self):
        _, csv_path = self.sample()
        dst = self.dir / "out.xlsx"
        code, _, _ = self.run_cli(["convert", str(csv_path), str(dst), "--coerce"])
        self.assertEqual(code, 0)
        table = read_sheet(dst)
        self.assertIsInstance(table.rows[0][3], int)

    def test_convert_missing_input_exit_2(self):
        code, _, err = self.run_cli(["convert", str(self.dir / "nope.xlsx"), str(self.dir / "o.csv")])
        self.assertEqual(code, 2)
        self.assertIn("错误", err)
        self.assertNotIn("Traceback", err)

    def test_convert_corrupt_input_exit_2(self):
        bad = self.dir / "bad.xlsx"
        bad.write_bytes(b"junk")
        code, _, err = self.run_cli(["convert", str(bad), str(self.dir / "o.csv")])
        self.assertEqual(code, 2)
        self.assertIn("错误", err)


class TestMergeSplitPivot(CliBase):
    def test_merge_two_files(self):
        xlsx, csv_path = self.sample()
        dst = self.dir / "merged.xlsx"
        code, out, _ = self.run_cli(["merge", str(dst), str(xlsx), str(csv_path)])
        self.assertEqual(code, 0)
        table = read_sheet(dst)
        # xlsx contributes both sheets (12 + 4 rows), csv 12 rows.
        self.assertEqual(table.n_rows, 28)

    def test_merge_with_dedupe(self):
        xlsx, _ = self.sample()
        dst = self.dir / "merged.xlsx"
        code, _, _ = self.run_cli(
            ["merge", str(dst), str(xlsx), str(xlsx), "--dedupe", "日期,区域,产品"])
        self.assertEqual(code, 0)
        # 通知模板 rows have no 日期/区域/产品 values (all None) -> dedupe
        # collapses them to one; 销售明细 12 unique keys stay.
        self.assertEqual(read_sheet(dst).n_rows, 13)

    def test_merge_unknown_dedupe_column(self):
        xlsx, _ = self.sample()
        code, _, err = self.run_cli(
            ["merge", str(self.dir / "m.xlsx"), str(xlsx), "--dedupe", "不存在"])
        self.assertEqual(code, 2)
        self.assertIn("找不到列", err)

    def test_split_by_region(self):
        xlsx, _ = self.sample()
        dst = self.dir / "split.xlsx"
        code, out, _ = self.run_cli(["split", str(xlsx), str(dst), "--by", "区域"])
        self.assertEqual(code, 0)
        self.assertEqual(sorted(list_sheets(dst)), ["华东", "华北", "华南"])
        self.assertIn("华东(4行)", out)

    def test_split_to_csv_rejected(self):
        xlsx, _ = self.sample()
        code, _, err = self.run_cli(
            ["split", str(xlsx), str(self.dir / "s.csv"), "--by", "区域"])
        self.assertEqual(code, 2)
        self.assertIn("错误", err)

    def test_split_unknown_column(self):
        xlsx, _ = self.sample()
        code, _, err = self.run_cli(
            ["split", str(xlsx), str(self.dir / "s.xlsx"), "--by", "不存在"])
        self.assertEqual(code, 2)
        self.assertIn("找不到列", err)

    def test_pivot(self):
        xlsx, _ = self.sample()
        dst = self.dir / "pivot.xlsx"
        code, out, _ = self.run_cli(
            ["pivot", str(xlsx), str(dst), "--keys", "区域", "--values", "销售额", "--agg", "sum,count"])
        self.assertEqual(code, 0)
        table = read_sheet(dst)
        self.assertEqual(table.headers, ["区域", "销售额_sum", "销售额_count"])
        self.assertEqual(table.n_rows, 3)

    def test_pivot_bad_agg(self):
        xlsx, _ = self.sample()
        code, _, err = self.run_cli(
            ["pivot", str(xlsx), str(self.dir / "p.xlsx"), "--keys", "区域",
             "--values", "销售额", "--agg", "median"])
        self.assertEqual(code, 2)
        self.assertIn("未知聚合方式", err)


class TestFillValidateBatch(CliBase):
    def test_fill_with_set(self):
        xlsx, _ = self.sample()
        dst = self.dir / "filled.xlsx"
        code, out, _ = self.run_cli(
            ["fill", str(xlsx), str(dst), "--set", "公司=示例科技有限公司",
             "--set", "月份=2026年12月", "--set", "负责人=张三", "--set", "目标=120"])
        self.assertEqual(code, 0)
        self.assertIn("替换 6 处", out)
        self.assertIn("缺失键：无", out)

    def test_fill_with_json_data(self):
        xlsx, _ = self.sample()
        data = self.dir / "data.json"
        data.write_text(json.dumps({"公司": "甲公司", "月份": "1月", "负责人": "李四", "目标": 99},
                                   ensure_ascii=False), encoding="utf-8")
        dst = self.dir / "filled.xlsx"
        code, _, _ = self.run_cli(["fill", str(xlsx), str(dst), "--data", str(data)])
        self.assertEqual(code, 0)
        template = read_sheet(dst, "通知模板")
        self.assertEqual(template.rows[0][1], "甲公司 1月 销售简报")

    def test_fill_missing_key_reported(self):
        xlsx, _ = self.sample()
        code, out, _ = self.run_cli(
            ["fill", str(xlsx), str(self.dir / "f.xlsx"), "--set", "公司=甲"])
        self.assertEqual(code, 0)
        self.assertIn("月份", out)

    def test_fill_strict_missing_exits_2(self):
        xlsx, _ = self.sample()
        code, _, err = self.run_cli(
            ["fill", str(xlsx), str(self.dir / "f.xlsx"), "--set", "公司=甲", "--strict"])
        self.assertEqual(code, 2)
        self.assertIn("缺少键", err)

    def test_fill_bad_set_pair(self):
        xlsx, _ = self.sample()
        code, _, err = self.run_cli(
            ["fill", str(xlsx), str(self.dir / "f.xlsx"), "--set", "没有等号"])
        self.assertEqual(code, 2)
        self.assertIn("k=v", err)

    def test_fill_no_data(self):
        xlsx, _ = self.sample()
        code, _, err = self.run_cli(["fill", str(xlsx), str(self.dir / "f.xlsx")])
        self.assertEqual(code, 2)
        self.assertIn("错误", err)

    def test_fill_bad_json(self):
        xlsx, _ = self.sample()
        data = self.dir / "bad.json"
        data.write_text("{not json", encoding="utf-8")
        code, _, err = self.run_cli(
            ["fill", str(xlsx), str(self.dir / "f.xlsx"), "--data", str(data)])
        self.assertEqual(code, 2)
        self.assertIn("JSON", err)

    def test_validate_text(self):
        xlsx, _ = self.sample()
        code, out, _ = self.run_cli(["validate", str(xlsx), "--keys", "日期,区域,产品"])
        self.assertEqual(code, 0)
        self.assertIn("12 行 × 8 列", out)
        self.assertIn("重复键（日期+区域+产品）：无", out)

    def test_validate_markdown_to_file(self):
        xlsx, _ = self.sample()
        dst = self.dir / "report.md"
        code, _, _ = self.run_cli(
            ["validate", str(xlsx), "--format", "markdown", "--out", str(dst)])
        self.assertEqual(code, 0)
        self.assertIn("# 校验报告：销售明细", dst.read_text(encoding="utf-8"))

    def test_validate_json(self):
        xlsx, _ = self.sample()
        code, out, _ = self.run_cli(["validate", str(xlsx), "--format", "json"])
        self.assertEqual(code, 0)
        data = json.loads(out)
        self.assertEqual(data["rows"], 12)

    def test_validate_unknown_key_column(self):
        xlsx, _ = self.sample()
        code, _, err = self.run_cli(["validate", str(xlsx), "--keys", "不存在"])
        self.assertEqual(code, 2)
        self.assertIn("找不到列", err)

    def test_batch(self):
        folder = self.dir / "in"
        folder.mkdir()
        write_workbook(folder / "a.xlsx", [Table(headers=["x"], rows=[[1]])])
        (folder / "bad.xlsx").write_bytes(b"junk")
        code, out, _ = self.run_cli(["batch", str(folder), "--out-dir", str(self.dir / "out")])
        self.assertEqual(code, 1)  # one failure -> exit 1, batch still completes
        self.assertIn("成功 1", out)
        self.assertTrue((self.dir / "out" / "summary.json").exists())

    def test_batch_all_ok_exit_0(self):
        folder = self.dir / "in"
        folder.mkdir()
        write_workbook(folder / "a.xlsx", [Table(headers=["x"], rows=[[1]])])
        code, _, _ = self.run_cli(["batch", str(folder), "--out-dir", str(self.dir / "out")])
        self.assertEqual(code, 0)

    def test_batch_missing_folder(self):
        code, _, err = self.run_cli(
            ["batch", str(self.dir / "nope"), "--out-dir", str(self.dir / "out")])
        self.assertEqual(code, 2)
        self.assertIn("文件夹不存在", err)


class TestArgErrors(CliBase):
    def test_no_subcommand_exits_nonzero(self):
        with self.assertRaises(SystemExit) as ctx:
            with redirect_stderr(io.StringIO()):
                main([])
        self.assertNotEqual(ctx.exception.code, 0)

    def test_unknown_subcommand_exits_nonzero(self):
        with self.assertRaises(SystemExit) as ctx:
            with redirect_stderr(io.StringIO()):
                main(["frobnicate"])
        self.assertNotEqual(ctx.exception.code, 0)

    def test_missing_required_arg_exits_nonzero(self):
        with self.assertRaises(SystemExit) as ctx:
            with redirect_stderr(io.StringIO()):
                main(["pivot", "in.xlsx"])
        self.assertNotEqual(ctx.exception.code, 0)

    def test_module_entrypoint_help(self):
        with self.assertRaises(SystemExit) as ctx:
            with redirect_stdout(io.StringIO()):
                main(["--help"])
        self.assertEqual(ctx.exception.code, 0)


if __name__ == "__main__":
    unittest.main()
