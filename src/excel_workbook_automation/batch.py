"""Batch folder processing: convert + validate every workbook in a folder.

Each ``.xlsx``/``.csv`` file in the folder is converted to CSV in the
output directory and summarised in ``summary.json``.  A single corrupt
file is recorded as an error entry and never aborts the batch — that is
the whole point of batch mode.
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .convert import load_table, write_csv
from .models import WorkbookError
from .transform import validate_table

__all__ = ["process_folder", "BatchSummary", "FileResult"]

_SUPPORTED = {".xlsx", ".csv"}


@dataclass
class FileResult:
    file: str
    ok: bool
    rows: int = 0
    columns: int = 0
    output: str = ""
    error: str = ""
    validation: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        data: dict[str, Any] = {
            "file": self.file,
            "ok": self.ok,
            "rows": self.rows,
            "columns": self.columns,
            "output": self.output,
        }
        if self.error:
            data["error"] = self.error
        if self.validation:
            data["validation"] = self.validation
        return data


@dataclass
class BatchSummary:
    folder: str
    out_dir: str
    results: list[FileResult] = field(default_factory=list)

    @property
    def total(self) -> int:
        return len(self.results)

    @property
    def succeeded(self) -> int:
        return sum(1 for r in self.results if r.ok)

    @property
    def failed(self) -> int:
        return self.total - self.succeeded

    def to_dict(self) -> dict[str, Any]:
        return {
            "folder": self.folder,
            "out_dir": self.out_dir,
            "total": self.total,
            "succeeded": self.succeeded,
            "failed": self.failed,
            "files": [r.to_dict() for r in self.results],
        }

    def render_text(self) -> str:
        lines = [
            f"批处理 {self.folder} -> {self.out_dir}：共 {self.total} 个文件，"
            f"成功 {self.succeeded}，失败 {self.failed}"
        ]
        for result in self.results:
            if result.ok:
                lines.append(
                    f"- OK {result.file}：{result.rows} 行 × {result.columns} 列 -> {result.output}"
                )
            else:
                lines.append(f"- FAIL {result.file}：{result.error}")
        return "\n".join(lines)


def process_folder(folder: str | Path, out_dir: str | Path) -> BatchSummary:
    """Convert every supported file in *folder* to CSV under *out_dir*.

    Writes ``summary.json`` into *out_dir* and returns the summary.  A
    missing folder raises WorkbookError; individual bad files do not.
    """
    src = Path(folder)
    if not src.exists():
        raise WorkbookError(f"文件夹不存在：{src} (folder not found)")
    if not src.is_dir():
        raise WorkbookError(f"不是文件夹：{src} (not a folder)")
    dst = Path(out_dir)
    try:
        dst.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise WorkbookError(f"无法创建输出文件夹：{dst}（{exc}）(cannot create output folder)") from exc
    files = sorted(
        p for p in src.iterdir() if p.is_file() and p.suffix.lower() in _SUPPORTED
    )
    summary = BatchSummary(folder=str(src), out_dir=str(dst))
    for path in files:
        try:
            table = load_table(path)
            out_name = f"{path.stem}.csv"
            write_csv(dst / out_name, table)
            report = validate_table(table)
            summary.results.append(
                FileResult(
                    file=path.name,
                    ok=True,
                    rows=table.n_rows,
                    columns=table.n_cols,
                    output=out_name,
                    validation=report.to_dict(),
                )
            )
        except WorkbookError as exc:
            summary.results.append(
                FileResult(file=path.name, ok=False, error=str(exc))
            )
        except OSError as exc:  # defensive: keep the batch alive
            summary.results.append(
                FileResult(file=path.name, ok=False, error=f"读取失败：{exc}")
            )
    summary_path = dst / "summary.json"
    try:
        summary_path.write_text(
            json.dumps(summary.to_dict(), ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    except OSError as exc:
        raise WorkbookError(
            f"写出汇总失败：{summary_path}（{exc}）(cannot write summary)"
        ) from exc
    return summary
