"""生成演示用的示例 Excel 文件。

用法：
    python examples/make_samples.py            # 生成到 examples/sample_data/
    python examples/make_samples.py 目标文件夹  # 生成到指定文件夹

会生成三个文件：一月.xlsx、二月.xlsx（表头相同，可合并），
格式不同.xlsx（表头不同，合并时会被自动跳过并提示）。
生成后再运行：
    python -m excel_batch_tools merge examples/sample_data 合并结果.xlsx
"""

from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook

SAMPLES = {
    "一月.xlsx": [["日期", "金额"], ["2026-01-01", 100], ["2026-01-02", 200]],
    "二月.xlsx": [["日期", "金额"], ["2026-02-01", 300]],
    "格式不同.xlsx": [["类别", "备注"], ["示例", "表头与另外两个文件不同"]],
}


def make_samples(target_dir: str | Path) -> Path:
    target = Path(target_dir)
    target.mkdir(parents=True, exist_ok=True)
    for filename, rows in SAMPLES.items():
        workbook = Workbook()
        sheet = workbook.active
        for row in rows:
            sheet.append(row)
        workbook.save(target / filename)
        print(f"已生成 {target / filename}")
    return target


if __name__ == "__main__":
    default_dir = Path(__file__).parent / "sample_data"
    make_samples(sys.argv[1] if len(sys.argv) > 1 else default_dir)
