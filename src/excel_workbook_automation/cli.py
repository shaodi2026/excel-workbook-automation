"""Command-line interface: ``python3 -m excel_workbook_automation <cmd>``.

Subcommands: sample, convert, merge, split, pivot, fill, validate, batch.

Error contract: user errors (missing files, corrupt workbooks, unknown
columns/sheets, bad JSON) print ``错误：<message>`` to stderr and exit 2 —
never a traceback.  Argument errors are handled by argparse (exit 2 with
usage).  Successful commands print a short deterministic summary.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Sequence

from .batch import process_folder
from .convert import convert_file, load_table, load_tables, save_table, save_tables
from .models import Table, WorkbookError
from .samples import write_sample_files
from .transform import fill_template, merge_tables, pivot, split_by_column, validate_table

__all__ = ["main", "build_parser"]


def _split_list(text: str | None) -> list[str]:
    if not text:
        return []
    return [part.strip() for part in text.split(",") if part.strip()]


def _sheet_arg(args: argparse.Namespace) -> str | int | None:
    if getattr(args, "sheet_index", None) is not None:
        return args.sheet_index
    return getattr(args, "sheet", None)


def _add_sheet_args(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--sheet", default=None, help="工作表名（默认第一张）")
    parser.add_argument("--sheet-index", type=int, default=None, help="工作表序号（0 起）")


# ---------------------------------------------------------------------------
# Subcommand handlers
# ---------------------------------------------------------------------------

def _cmd_sample(args: argparse.Namespace) -> int:
    paths = write_sample_files(args.out_dir)
    print(f"已生成示例工作簿：{paths['xlsx']}")
    print(f"已生成示例 CSV：{paths['csv']}")
    print("工作表：销售明细（12 行）、通知模板（4 行）")
    return 0


def _cmd_convert(args: argparse.Namespace) -> int:
    table = convert_file(
        args.input, args.output, sheet=_sheet_arg(args), coerce=args.coerce
    )
    print(f"已转换 {args.input} -> {args.output}：{table.n_rows} 行 × {table.n_cols} 列")
    return 0


def _cmd_merge(args: argparse.Namespace) -> int:
    tables: list[Table] = []
    for path in args.inputs:
        tables.extend(load_tables(path, coerce=args.coerce))
    merged = merge_tables(tables, dedupe_keys=_split_list(args.dedupe) or None)
    save_table(args.output, merged)
    print(
        f"已合并 {len(args.inputs)} 个文件（{len(tables)} 张表）-> {args.output}："
        f"{merged.n_rows} 行 × {merged.n_cols} 列"
    )
    return 0


def _cmd_split(args: argparse.Namespace) -> int:
    table = load_table(args.input, sheet=_sheet_arg(args))
    parts = split_by_column(table, args.by)
    if Path(args.output).suffix.lower() == ".csv":
        raise WorkbookError("split 输出必须是 .xlsx（多张工作表）(split output must be xlsx)")
    save_tables(args.output, parts)
    names = "、".join(f"{p.name}({p.n_rows}行)" for p in parts)
    print(f"已按列 {args.by} 拆分 -> {args.output}：{names}")
    return 0


def _cmd_pivot(args: argparse.Namespace) -> int:
    table = load_table(args.input, sheet=_sheet_arg(args))
    result = pivot(
        table,
        keys=_split_list(args.keys),
        values=_split_list(args.values),
        aggs=_split_list(args.agg) or ["sum"],
    )
    save_table(args.output, result)
    print(
        f"透视完成 -> {args.output}：{result.n_rows} 组 × {result.n_cols} 列"
        f"（{', '.join(result.headers)}）"
    )
    return 0


def _load_fill_mapping(args: argparse.Namespace) -> dict[str, Any]:
    mapping: dict[str, Any] = {}
    if args.data:
        path = Path(args.data)
        if not path.exists():
            raise WorkbookError(f"数据文件不存在：{path} (data file not found)")
        try:
            parsed = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            raise WorkbookError(f"数据文件不是有效的 JSON：{path}（{exc}）(invalid json)") from exc
        if not isinstance(parsed, dict):
            raise WorkbookError("数据 JSON 必须是对象 {键: 值} (json data must be an object)")
        mapping.update(parsed)
    for pair in args.set or []:
        if "=" not in pair:
            raise WorkbookError(f"--set 需要 k=v 形式，收到：{pair!r} (bad --set pair)")
        key, value = pair.split("=", 1)
        mapping[key.strip()] = value
    if not mapping:
        raise WorkbookError("fill 需要 --data JSON 文件或至少一个 --set k=v (no fill data)")
    return mapping


def _cmd_fill(args: argparse.Namespace) -> int:
    mapping = _load_fill_mapping(args)
    tables = load_tables(args.input)
    filled: list[Table] = []
    total_replaced = 0
    total_cells = 0
    missing: set[str] = set()
    for table in tables:
        new_table, report = fill_template(table, mapping, strict=args.strict)
        filled.append(new_table)
        total_replaced += report.replaced
        total_cells += report.cells_changed
        missing.update(report.missing_keys)
    save_tables(args.output, filled)
    missing_text = "、".join(sorted(missing)) if missing else "无"
    print(
        f"模板填充完成 -> {args.output}：替换 {total_replaced} 处，"
        f"改动 {total_cells} 个单元格，缺失键：{missing_text}"
    )
    return 0


def _cmd_validate(args: argparse.Namespace) -> int:
    table = load_table(args.input, sheet=_sheet_arg(args))
    report = validate_table(table, key_columns=_split_list(args.keys) or None)
    if args.format == "markdown":
        text = report.render_markdown()
    elif args.format == "json":
        text = json.dumps(report.to_dict(), ensure_ascii=False, indent=2) + "\n"
    else:
        text = report.render_text() + "\n"
    if args.out:
        out = Path(args.out)
        try:
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(text, encoding="utf-8")
        except OSError as exc:
            raise WorkbookError(f"写出报告失败：{out}（{exc}）(cannot write report)") from exc
        print(f"校验报告已写出：{out}")
    else:
        sys.stdout.write(text)
    return 0


def _cmd_batch(args: argparse.Namespace) -> int:
    summary = process_folder(args.folder, args.out_dir)
    print(summary.render_text())
    print(f"汇总：{Path(args.out_dir) / 'summary.json'}")
    return 0 if summary.failed == 0 else 1


# ---------------------------------------------------------------------------
# Parser
# ---------------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel-workbook-automation",
        description="零依赖 Excel 工作簿自动化：XLSX/CSV 转换、合并、拆分、透视、模板填充、校验与批处理。",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("sample", help="生成确定性示例数据（xlsx+csv）")
    p.add_argument("--out-dir", default="sample_data", help="输出文件夹（默认 sample_data）")
    p.set_defaults(func=_cmd_sample)

    p = sub.add_parser("convert", help="CSV 与 XLSX 互转")
    p.add_argument("input", help="输入文件（.xlsx/.csv）")
    p.add_argument("output", help="输出文件（.xlsx/.csv）")
    _add_sheet_args(p)
    p.add_argument("--coerce", action="store_true", help="CSV->XLSX 时推断数字/布尔类型")
    p.set_defaults(func=_cmd_convert)

    p = sub.add_parser("merge", help="合并多个文件（表头并集对齐）")
    p.add_argument("output", help="输出文件")
    p.add_argument("inputs", nargs="+", help="输入文件（一个或多个）")
    p.add_argument("--dedupe", default=None, help="按这些列去重（逗号分隔，保留首行）")
    p.add_argument("--coerce", action="store_true", help="CSV 输入时推断类型")
    p.set_defaults(func=_cmd_merge)

    p = sub.add_parser("split", help="按列值拆分到多张工作表")
    p.add_argument("input")
    p.add_argument("output", help="输出 .xlsx")
    p.add_argument("--by", required=True, help="拆分依据列名")
    _add_sheet_args(p)
    p.set_defaults(func=_cmd_split)

    p = sub.add_parser("pivot", help="分组聚合透视")
    p.add_argument("input")
    p.add_argument("output")
    p.add_argument("--keys", required=True, help="分组列（逗号分隔）")
    p.add_argument("--values", required=True, help="聚合数值列（逗号分隔）")
    p.add_argument("--agg", default="sum", help="聚合方式 sum/count/avg/min/max（逗号分隔）")
    _add_sheet_args(p)
    p.set_defaults(func=_cmd_pivot)

    p = sub.add_parser("fill", help="替换 {{键}} 模板占位符")
    p.add_argument("input")
    p.add_argument("output")
    p.add_argument("--data", default=None, help="JSON 数据文件 {键: 值}")
    p.add_argument("--set", action="append", default=None, help="k=v，可重复")
    p.add_argument("--strict", action="store_true", help="有缺失键时报错退出")
    p.set_defaults(func=_cmd_fill)

    p = sub.add_parser("validate", help="生成数据校验报告")
    p.add_argument("input")
    p.add_argument("--keys", default=None, help="重复键检测列（逗号分隔）")
    p.add_argument("--format", choices=["text", "markdown", "json"], default="text")
    p.add_argument("--out", default=None, help="报告写出到文件")
    _add_sheet_args(p)
    p.set_defaults(func=_cmd_validate)

    p = sub.add_parser("batch", help="批处理文件夹（转 CSV + 校验汇总）")
    p.add_argument("folder")
    p.add_argument("--out-dir", required=True, help="输出文件夹")
    p.set_defaults(func=_cmd_batch)

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.func(args))
    except WorkbookError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    except BrokenPipeError:
        return 0
    except OSError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
