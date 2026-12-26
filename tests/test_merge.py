"""merge 模块的单元测试。"""

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from excel_batch_tools.merge import merge_excel_files


def write_xlsx(path, rows):
    workbook = Workbook()
    sheet = workbook.active
    for row in rows:
        sheet.append(row)
    workbook.save(path)


class MergeExcelFilesTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.src = Path(self.tmp.name) / "input"
        self.src.mkdir()
        self.out = Path(self.tmp.name) / "合并结果.xlsx"

    def tearDown(self):
        self.tmp.cleanup()

    def test_merges_same_header_and_marks_source(self):
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        write_xlsx(self.src / "二月.xlsx", [["日期", "金额"], ["2026-02-01", 300]])

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.row_count, 2)
        self.assertEqual(result.skipped_files, [])
        rows = list(
            load_workbook(self.out, read_only=True).active.iter_rows(values_only=True)
        )
        self.assertEqual(rows[0], ("日期", "金额", "来源文件"))
        self.assertEqual(rows[1], ("2026-01-01", 100, "一月.xlsx"))
        self.assertEqual(rows[2], ("2026-02-01", 300, "二月.xlsx"))

    def test_skips_different_header(self):
        write_xlsx(self.src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
        write_xlsx(self.src / "格式不同.xlsx", [["类别", "备注"], ["示例", "不同表头"]])

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.row_count, 1)
        self.assertEqual(result.skipped_files, ["格式不同.xlsx"])

    def test_ignores_blank_rows(self):
        write_xlsx(
            self.src / "一月.xlsx",
            [["日期", "金额"], ["2026-01-01", 100], [None, None]],
        )

        result = merge_excel_files(self.src, self.out)

        self.assertEqual(result.row_count, 1)

    def test_raises_when_no_xlsx(self):
        with self.assertRaises(ValueError):
            merge_excel_files(self.src, self.out)

    def test_raises_when_folder_missing(self):
        with self.assertRaises(ValueError):
            merge_excel_files(Path(self.tmp.name) / "不存在", self.out)


if __name__ == "__main__":
    unittest.main()
