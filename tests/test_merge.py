"""merge 模块的单元测试。"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from excel_batch_tools.merge import merge_excel_files


def write_xlsx(path: Path, rows: list, title: str | None = None) -> None:
    workbook = Workbook()
    sheet = workbook.active
    if title:
        sheet.title = title
    for row in rows:
        sheet.append(row)
    workbook.save(path)


def read_output(path: Path) -> list[tuple]:
    workbook = load_workbook(path, read_only=True)
    try:
        return list(workbook.active.iter_rows(values_only=True))
    finally:
        workbook.close()


class MergeExcelFilesTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.src = Path(self.tmp.name) / "input"
        self.src.mkdir()
        self.out = Path(self.tmp.name) / "合并结果.xlsx"

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_merges_same_header_and_marks_source(self) -> None:
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        write_xlsx(self.src / "二月.xlsx", [["日期", "金额"], ["2026-02-01", 300]])

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.row_count, 2)
        self.assertEqual(result.skipped_files, [])
        rows = read_output(self.out)
        self.assertEqual(rows[0], ("日期", "金额", "来源文件"))
        self.assertEqual(rows[1], ("2026-01-01", 100, "一月.xlsx"))
        self.assertEqual(rows[2], ("2026-02-01", 300, "二月.xlsx"))

    def test_chinese_and_space_in_path(self) -> None:
        src = Path(self.tmp.name) / "中文 文件夹"
        src.mkdir()
        write_xlsx(src / "一月 表.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        out = Path(self.tmp.name) / "输出 结果.xlsx"

        result = merge_excel_files(src, out)

        self.assertEqual(result.row_count, 1)
        self.assertEqual(read_output(out)[1], ("2026-01-01", 100, "一月 表.xlsx"))

    def test_skips_different_header_with_reason(self) -> None:
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        write_xlsx(self.src / "格式不同.xlsx", [["类别", "备注"], ["示例", "不同表头"]])

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.row_count, 1)
        self.assertEqual(result.skipped_files, ["格式不同.xlsx"])
        self.assertEqual(result.skipped_reasons["格式不同.xlsx"], "表头不一致")

    def test_first_file_empty_and_header_normalized(self) -> None:
        # 第一个文件（排序靠前）是空表；第二个文件表头前有空行、
        # 表头带首尾空格和尾随 None，都应被标准化
        write_xlsx(self.src / "00空.xlsx", [])
        write_xlsx(
            self.src / "一月.xlsx",
            [[None, None], [" 日期 ", " 金额 ", None], ["2026-01-01", 100]],
        )

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.skipped_reasons["00空.xlsx"], "空文件")
        self.assertEqual(result.header, ["日期", "金额"])
        self.assertEqual(result.row_count, 1)

    def test_ignores_blank_and_whitespace_rows(self) -> None:
        write_xlsx(
            self.src / "一月.xlsx",
            [
                ["日期", "金额"],
                ["2026-01-01", 100],
                [None, None],
                ["   ", ""],
                ["2026-01-02", 200],
            ],
        )

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.row_count, 2)

    def test_short_row_padded_and_wide_row_truncated_with_warning(self) -> None:
        write_xlsx(
            self.src / "一月.xlsx",
            [
                ["日期", "金额"],
                ["2026-01-01"],
                ["2026-01-02", 200, "多余列"],
            ],
        )

        result = merge_excel_files(self.src, self.out)

        rows = read_output(self.out)
        self.assertEqual(rows[1], ("2026-01-01", None, "一月.xlsx"))
        self.assertEqual(rows[2], ("2026-01-02", 200, "一月.xlsx"))
        self.assertEqual(len(result.warnings), 1)
        self.assertIn("超出表头宽度", result.warnings[0])

    def test_skips_lock_corrupt_hidden_and_xlsx_subdir(self) -> None:
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        write_xlsx(self.src / "~$一月.xlsx", [["日期", "金额"], ["x", 1]])
        (self.src / "损坏.xlsx").write_bytes(b"this is not a zip file")
        write_xlsx(self.src / "._隐藏.xlsx", [["日期", "金额"], ["x", 1]])
        (self.src / "子目录.xlsx").mkdir()

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.row_count, 1)
        self.assertEqual(result.skipped_reasons["~$一月.xlsx"], "Excel 临时锁文件")
        self.assertIn("损坏", result.skipped_reasons["损坏.xlsx"])
        self.assertNotIn("._隐藏.xlsx", result.skipped_reasons)
        self.assertNotIn("子目录.xlsx", result.skipped_reasons)

    def test_uppercase_extension_accepted(self) -> None:
        write_xlsx(self.src / "一月.XLSX", [["日期", "金额"], ["2026-01-01", 100]])

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.row_count, 1)

    def test_output_inside_input_dir_not_swallowed_on_rerun(self) -> None:
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        out = self.src / "00_合并结果.xlsx"

        first = merge_excel_files(self.src, out)
        second = merge_excel_files(self.src, out)

        self.assertEqual(first.row_count, 1)
        self.assertEqual(second.row_count, 1)
        self.assertEqual(second.skipped_reasons["00_合并结果.xlsx"], "输出文件自身")

    def test_source_column_name_collision_avoided(self) -> None:
        write_xlsx(
            self.src / "一月.xlsx",
            [["日期", "来源文件"], ["2026-01-01", "手工填写"]],
        )

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.source_column, "来源文件_2")
        rows = read_output(self.out)
        self.assertEqual(rows[0], ("日期", "来源文件", "来源文件_2"))
        self.assertEqual(rows[1], ("2026-01-01", "手工填写", "一月.xlsx"))

    def test_header_only_file_outputs_zero_rows(self) -> None:
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"]])

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.row_count, 0)
        self.assertEqual(read_output(self.out), [("日期", "金额", "来源文件")])

    def test_output_sheet_title_and_freeze_panes(self) -> None:
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])

        merge_excel_files(self.src, self.out)

        workbook = load_workbook(self.out)
        try:
            self.assertEqual(workbook.active.title, "合并结果")
            self.assertEqual(workbook.active.freeze_panes, "A2")
        finally:
            workbook.close()

    def test_sheet_by_name_and_index(self) -> None:
        workbook = Workbook()
        first = workbook.active
        first.title = "说明"
        first.append(["这是说明页"])
        data = workbook.create_sheet("数据")
        data.append(["日期", "金额"])
        data.append(["2026-01-01", 100])
        workbook.save(self.src / "一月.xlsx")

        by_name = merge_excel_files(self.src, self.out, sheet="数据")
        self.assertEqual(by_name.row_count, 1)
        self.assertEqual(by_name.header, ["日期", "金额"])

        by_index = merge_excel_files(self.src, self.out, sheet=2)
        self.assertEqual(by_index.row_count, 1)

        by_index_str = merge_excel_files(self.src, self.out, sheet="2")
        self.assertEqual(by_index_str.row_count, 1)

    def test_missing_sheet_skips_file(self) -> None:
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        write_xlsx(self.src / "二月.xlsx", [["日期", "金额"], ["2026-02-01", 300]])

        # 两个文件都没有「数据」表，全部跳过后应抛 ValueError
        with self.assertRaises(ValueError):
            merge_excel_files(self.src, self.out, sheet="数据")

    def test_recursive_uses_relative_source_path(self) -> None:
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        sub = self.src / "子文件夹"
        sub.mkdir()
        write_xlsx(sub / "二月.xlsx", [["日期", "金额"], ["2026-02-01", 300]])

        flat = merge_excel_files(self.src, self.out)
        self.assertEqual(flat.row_count, 1)

        deep = merge_excel_files(self.src, self.out, recursive=True)
        self.assertEqual(deep.row_count, 2)
        rows = read_output(self.out)
        sources = {row[2] for row in rows[1:]}
        self.assertEqual(sources, {"一月.xlsx", "子文件夹/二月.xlsx"})

    def test_raises_when_all_files_empty(self) -> None:
        write_xlsx(self.src / "空.xlsx", [])
        with self.assertRaises(ValueError):
            merge_excel_files(self.src, self.out)

    def test_raises_when_no_xlsx(self) -> None:
        with self.assertRaises(ValueError):
            merge_excel_files(self.src, self.out)

    def test_raises_when_folder_missing(self) -> None:
        with self.assertRaises(ValueError):
            merge_excel_files(Path(self.tmp.name) / "不存在", self.out)

    def test_raises_when_input_is_file(self) -> None:
        a_file = Path(self.tmp.name) / "文件.xlsx"
        write_xlsx(a_file, [["日期"]])
        with self.assertRaises(ValueError):
            merge_excel_files(a_file, self.out)

    def test_raises_when_output_is_directory(self) -> None:
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        out_dir = Path(self.tmp.name) / "输出.xlsx"
        out_dir.mkdir()
        with self.assertRaises(ValueError):
            merge_excel_files(self.src, out_dir)

    def test_raises_when_output_not_xlsx(self) -> None:
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        with self.assertRaises(ValueError):
            merge_excel_files(self.src, Path(self.tmp.name) / "结果.csv")


if __name__ == "__main__":
    unittest.main()
