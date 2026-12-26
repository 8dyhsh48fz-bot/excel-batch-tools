"""把一个文件夹里的多个 .xlsx 按相同表头合并成一张总表。

规则：
- 以第一个（按文件名排序）非空文件的第一行非空行作为标准表头；
- 表头与标准表头不一致、为空、损坏等文件会被跳过并记录原因，不会硬混；
- 每行数据末尾追加一列「来源文件」，方便追溯这行来自哪个文件
  （原表头已有该列名时自动避让为「来源文件_2」等）；
- 全空的数据行会被忽略，数据行按表头宽度补齐或截断，来源列不错位；
- 输出先写临时文件再原子替换，失败不会留下写了一半的结果文件。
"""

from __future__ import annotations

import os
import tempfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Optional, Union
from zipfile import BadZipFile

SOURCE_COLUMN = "来源文件"


@dataclass
class MergeResult:
    """一次合并的结果摘要。"""

    output_file: Path
    header: list
    row_count: int
    merged_files: list = field(default_factory=list)
    skipped_files: list = field(default_factory=list)
    # 文件名（递归时为相对路径） -> 跳过原因，如「空文件」「表头不一致」
    skipped_reasons: dict[str, str] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    # 实际使用的来源列名；原表头已有「来源文件」时为「来源文件_2」等
    source_column: str = SOURCE_COLUMN


class _SkipFile(Exception):
    """内部信号：当前文件跳过，args[0] 为中文原因。"""


def _load_openpyxl() -> tuple[Any, Any, Any]:
    """延迟导入 openpyxl，未安装时给出中文安装提示。"""
    try:
        from openpyxl import Workbook, load_workbook
        from openpyxl.utils.exceptions import InvalidFileException
    except ImportError as exc:
        raise RuntimeError(
            "缺少依赖 openpyxl，请先执行：pip install -r requirements.txt"
        ) from exc
    return Workbook, load_workbook, InvalidFileException


def _validate_paths(src_dir: Union[str, Path], out_file: Union[str, Path]) -> tuple[Path, Path]:
    src = Path(src_dir)
    if not src.exists():
        raise ValueError(f"输入文件夹不存在：{src}")
    if not src.is_dir():
        raise ValueError(f"输入不是文件夹：{src}")

    output = Path(out_file)
    if output.is_dir():
        raise ValueError(f"输出路径是已存在的目录：{output}")
    if output.suffix.lower() != ".xlsx":
        raise ValueError(f"输出文件必须是 .xlsx 后缀：{output}")
    return src, output


def _is_empty_cell(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def _is_blank_row(row: tuple) -> bool:
    return all(_is_empty_cell(value) for value in row)


def _trim_trailing_empty(cells: list) -> list:
    end = len(cells)
    while end > 0 and _is_empty_cell(cells[end - 1]):
        end -= 1
    return cells[:end]


def _normalize_header(row: tuple) -> list:
    header = _trim_trailing_empty(list(row))
    return [value.strip() if isinstance(value, str) else value for value in header]


def _scan_candidates(
    src: Path, output: Path, recursive: bool, result_reasons: dict[str, str]
) -> tuple[list[tuple[Path, str]], bool]:
    """扫描候选 .xlsx 文件，返回 ([(路径, 来源标注)], 是否见过任何 .xlsx)。

    隐藏文件与非 .xlsx 文件静默忽略；锁文件与输出文件自身记入跳过原因。
    """
    if recursive:
        paths = []
        for root, dirnames, filenames in os.walk(src):
            # 不进入隐藏目录（如 .git），排序保证结果稳定
            dirnames[:] = sorted(
                (d for d in dirnames if not d.startswith(".")),
                key=lambda d: d.lower(),
            )
            for name in filenames:
                paths.append(Path(root) / name)
        paths.sort(key=lambda p: p.relative_to(src).as_posix().lower())
    else:
        paths = sorted(src.iterdir(), key=lambda p: p.name.lower())

    output_resolved = output.resolve()
    candidates: list[tuple[Path, str]] = []
    seen_xlsx = False
    for path in paths:
        if path.name.startswith("."):
            continue
        if not path.is_file() or path.suffix.lower() != ".xlsx":
            continue
        seen_xlsx = True
        label = path.relative_to(src).as_posix() if recursive else path.name
        if path.name.startswith("~$"):
            result_reasons[label] = "Excel 临时锁文件"
            continue
        if path.resolve() == output_resolved:
            result_reasons[label] = "输出文件自身"
            continue
        candidates.append((path, label))
    return candidates, seen_xlsx


def _select_sheet(workbook: Any, sheet: Optional[Union[str, int]]) -> Any:
    """按名称或 1-based 序号选工作表；None 表示 active sheet。"""
    if sheet is None:
        selected = workbook.active
    elif isinstance(sheet, int):
        if not 1 <= sheet <= len(workbook.worksheets):
            raise _SkipFile(f"工作表序号超出范围：{sheet}")
        selected = workbook.worksheets[sheet - 1]
    elif sheet in workbook.sheetnames:
        selected = workbook[sheet]
    elif sheet.isdigit():
        index = int(sheet)
        if not 1 <= index <= len(workbook.worksheets):
            raise _SkipFile(f"工作表序号超出范围：{sheet}")
        selected = workbook.worksheets[index - 1]
    else:
        raise _SkipFile(f"找不到工作表：{sheet}")
    if selected is None or not hasattr(selected, "iter_rows"):
        raise _SkipFile("工作表不可读")
    return selected


def _read_single_workbook(
    path: Path,
    load_workbook: Any,
    invalid_file_exc: type,
    sheet: Optional[Union[str, int]],
) -> tuple[list, list[list]]:
    """流式读取单个文件，返回 (标准化表头, 数据行列表)。

    文件为空或读不了时抛 _SkipFile（带中文原因），不中断整批合并。
    """
    workbook = None
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
        selected = _select_sheet(workbook, sheet)
        header: Optional[list] = None
        rows: list[list] = []
        for row in selected.iter_rows(values_only=True):
            if _is_blank_row(row):
                continue
            if header is None:
                header = _normalize_header(row)
            else:
                rows.append(list(row))
    except _SkipFile:
        raise
    except (BadZipFile, invalid_file_exc):
        raise _SkipFile("文件损坏或不是有效的 xlsx")
    except PermissionError:
        raise _SkipFile("无权限读取")
    except (OSError, KeyError, ET.ParseError, ValueError) as exc:
        raise _SkipFile(f"读取失败（{type(exc).__name__}）")
    finally:
        if workbook is not None:
            workbook.close()

    if header is None:
        raise _SkipFile("空文件")
    return header, rows


def _align_row(row: list, width: int) -> tuple[list, bool]:
    """把数据行对齐到表头宽度，返回 (对齐后的行, 是否截断了非空内容)。"""
    trimmed = _trim_trailing_empty(row)
    truncated = len(trimmed) > width
    aligned = trimmed[:width]
    if len(aligned) < width:
        aligned = aligned + [None] * (width - len(aligned))
    return aligned, truncated


def _unique_source_column(header: list) -> str:
    if SOURCE_COLUMN not in header:
        return SOURCE_COLUMN
    index = 2
    while f"{SOURCE_COLUMN}_{index}" in header:
        index += 1
    return f"{SOURCE_COLUMN}_{index}"


def _write_output_workbook(
    workbook_cls: Any,
    output: Path,
    header: list,
    source_column: str,
    rows: list[list],
) -> None:
    """先写同目录临时文件再原子替换，避免留下写了一半的结果。"""
    if str(output.parent) not in ("", "."):
        output.parent.mkdir(parents=True, exist_ok=True)
    parent = output.parent if str(output.parent) not in ("", ".") else Path(".")

    workbook = workbook_cls()
    sheet = workbook.active
    sheet.title = "合并结果"
    sheet.freeze_panes = "A2"
    sheet.append(header + [source_column])
    for row in rows:
        sheet.append(row)

    tmp_path: Optional[Path] = None
    try:
        with tempfile.NamedTemporaryFile(
            delete=False, suffix=".xlsx", prefix=".tmp-merge-", dir=str(parent)
        ) as tmp:
            tmp_path = Path(tmp.name)
        workbook.save(tmp_path)
        os.replace(tmp_path, output)
        tmp_path = None
    except Exception as exc:
        if tmp_path is not None:
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise ValueError(
            f"无法写入输出文件（可能正被 Excel 打开）：{output}"
        ) from exc


def merge_excel_files(
    src_dir: Union[str, Path],
    out_file: Union[str, Path],
    sheet: Optional[Union[str, int]] = None,
    recursive: bool = False,
) -> MergeResult:
    """合并 ``src_dir`` 下所有 .xlsx 到 ``out_file``，返回 MergeResult。

    ``sheet`` 可指定工作表名称或 1-based 序号（默认每个文件的 active sheet）；
    ``recursive`` 为 True 时递归扫描子文件夹，来源列记录相对路径。
    输入路径不合法、没有 .xlsx 文件、或所有文件都为空/无法读取时抛 ValueError；
    未安装 openpyxl 时抛 RuntimeError。由调用方决定怎么提示用户。
    """
    src, output = _validate_paths(src_dir, out_file)
    workbook_cls, load_workbook, invalid_file_exc = _load_openpyxl()

    skipped_reasons: dict[str, str] = {}
    candidates, seen_xlsx = _scan_candidates(src, output, recursive, skipped_reasons)
    if not seen_xlsx:
        raise ValueError(f"文件夹里没有 .xlsx 文件：{src}")

    header: Optional[list] = None
    rows: list[list] = []
    merged_files: list[str] = []
    warnings: list[str] = []

    for path, label in candidates:
        try:
            current_header, data_rows = _read_single_workbook(
                path, load_workbook, invalid_file_exc, sheet
            )
        except _SkipFile as skip:
            skipped_reasons[label] = str(skip)
            continue

        if header is None:
            header = current_header
        if current_header != header:
            skipped_reasons[label] = "表头不一致"
            continue

        merged_files.append(label)
        warned = False
        for row in data_rows:
            aligned, truncated = _align_row(row, len(header))
            if truncated and not warned:
                warned = True
            rows.append(aligned + [label])
        if warned:
            warnings.append(f"{label} 有数据行超出表头宽度，超出部分已截断")

    if header is None:
        raise ValueError("所有 .xlsx 文件都是空的或无法读取，没有可合并的数据")

    source_column = _unique_source_column(header)
    _write_output_workbook(workbook_cls, output, header, source_column, rows)

    return MergeResult(
        output_file=output,
        header=header,
        row_count=len(rows),
        merged_files=merged_files,
        skipped_files=list(skipped_reasons),
        skipped_reasons=skipped_reasons,
        warnings=warnings,
        source_column=source_column,
    )

