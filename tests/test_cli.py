"""命令行入口的单元测试。"""

import io
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

from openpyxl import Workbook

from excel_batch_tools.cli import main


class CliTest(unittest.TestCase):
    def run_cli(self, argv):
        stdout, stderr = io.StringIO(), io.StringIO()
        with redirect_stdout(stdout), redirect_stderr(stderr):
            code = main(argv)
        return code, stdout.getvalue(), stderr.getvalue()

    def test_help_exits_zero(self):
        with redirect_stdout(io.StringIO()):
            with self.assertRaises(SystemExit) as ctx:
                main(["--help"])
        self.assertEqual(ctx.exception.code, 0)

    def test_merge_command(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "input"
            src.mkdir()
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["日期", "金额"])
            sheet.append(["2026-01-01", 100])
            workbook.save(src / "一月.xlsx")
            out = Path(tmp) / "合并结果.xlsx"

            code, stdout, _ = self.run_cli(["merge", str(src), str(out)])

            self.assertEqual(code, 0)
            self.assertIn("共 1 行", stdout)
            self.assertTrue(out.exists())

    def test_rename_preview_then_apply(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "a.txt"
            target.write_text("a", encoding="utf-8")

            code, stdout, _ = self.run_cli(["rename", tmp, "2026-"])
            self.assertEqual(code, 0)
            self.assertIn("只是预览", stdout)
            self.assertTrue(target.exists())

            code, stdout, _ = self.run_cli(["rename", tmp, "2026-", "--apply"])
            self.assertEqual(code, 0)
            self.assertIn("已执行改名 1 个文件", stdout)
            self.assertTrue((Path(tmp) / "2026-a.txt").exists())

    def test_missing_folder_returns_error_code(self):
        code, _, stderr = self.run_cli(["merge", "/不存在的文件夹", "out.xlsx"])
        self.assertEqual(code, 1)
        self.assertIn("错误", stderr)


if __name__ == "__main__":
    unittest.main()
