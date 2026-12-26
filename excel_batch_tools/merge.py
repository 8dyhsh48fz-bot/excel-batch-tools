"""把一个文件夹里的多个 .xlsx 按相同表头合并成一张总表。

规则：
- 以第一个（按文件名排序）非空文件的第一行作为标准表头；
- 表头与标准表头不一致的文件会被跳过并记录下来，不会硬混；
- 每行数据末尾追加一列「来源文件」，方便追溯这行来自哪个文件；
- 全空的数据行会被忽略。
"""

from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook, load_workbook


@dataclass
class MergeResult:
    """一次合并的结果摘要。"""

    output_file: Path
    header: list
    row_count: int
    merged_files: list = field(default_factory=list)
    skipped_files: list = field(default_factory=list)


def merge_excel_files(src_dir, out_file):
    """合并 ``src_dir`` 下所有 .xlsx 到 ``out_file``，返回 MergeResult。

    文件夹不存在或里面没有 .xlsx 文件时抛出 ValueError，
    由调用方（例如命令行入口）决定怎么提示用户。
    """
    src = Path(src_dir)
    if not src.is_dir():
        raise ValueError(f"输入文件夹不存在：{src}")

    files = sorted(src.glob("*.xlsx"))
    if not files:
        raise ValueError(f"文件夹里没有 .xlsx 文件：{src}")

    header = None
    rows = []
    merged_files = []
    skipped_files = []

    for file_path in files:
        workbook = load_workbook(file_path, read_only=True, data_only=True)
        try:
            data = list(workbook.active.iter_rows(values_only=True))
        finally:
            workbook.close()

        if not data:
            skipped_files.append(file_path.name)
            continue

        current_header = list(data[0])
        if header is None:
            header = current_header
        if current_header != header:
            skipped_files.append(file_path.name)
            continue

        merged_files.append(file_path.name)
        for row in data[1:]:
            if any(value is not None for value in row):
                rows.append(list(row) + [file_path.name])

    if header is None:
        raise ValueError("所有 .xlsx 文件都是空的，没有可合并的数据")

    output = Path(out_file)
    if output.parent != Path(""):
        output.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "合并结果"
    sheet.append(header + ["来源文件"])
    for row in rows:
        sheet.append(row)
    workbook.save(output)

    return MergeResult(
        output_file=output,
        header=header,
        row_count=len(rows),
        merged_files=merged_files,
        skipped_files=skipped_files,
    )
