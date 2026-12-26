"""命令行入口的单元测试。"""

from __future__ import annotations

import io
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

from openpyxl import Workbook

from excel_batch_tools.cli import main


def write_xlsx(path: Path, rows: list) -> None:
    workbook = Workbook()
    sheet = workbook.active
    for row in rows:
        sheet.append(row)
    workbook.save(path)


class CliTest(unittest.TestCase):
    def run_cli(self, argv: list[str]) -> tuple[int, str, str]:
        stdout, stderr = io.StringIO(), io.StringIO()
        with redirect_stdout(stdout), redirect_stderr(stderr):
            code = main(argv)
        return code, stdout.getvalue(), stderr.getvalue()

    def test_help_exits_zero(self) -> None:
        with redirect_stdout(io.StringIO()):
            with self.assertRaises(SystemExit) as ctx:
                main(["--help"])
        self.assertEqual(ctx.exception.code, 0)

    def test_version_exits_zero(self) -> None:
        stdout = io.StringIO()
        with redirect_stdout(stdout):
            with self.assertRaises(SystemExit) as ctx:
                main(["--version"])
        self.assertEqual(ctx.exception.code, 0)
        self.assertIn("0.1.0", stdout.getvalue())

    def test_merge_command(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "input"
            src.mkdir()
            write_xlsx(src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
            out = Path(tmp) / "合并结果.xlsx"

            code, stdout, _ = self.run_cli(["merge", str(src), str(out)])

            self.assertEqual(code, 0)
            self.assertIn("共 1 行", stdout)
            self.assertTrue(out.exists())

    def test_merge_skip_reasons_grouped(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "input"
            src.mkdir()
            write_xlsx(src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
            write_xlsx(src / "空.xlsx", [])
            write_xlsx(src / "格式不同.xlsx", [["类别", "备注"], ["示例", "不同"]])
            out = Path(tmp) / "合并结果.xlsx"

            code, stdout, _ = self.run_cli(["merge", str(src), str(out)])

            self.assertEqual(code, 0)
            self.assertIn("已跳过（空文件）: 空.xlsx", stdout)
            self.assertIn("已跳过（表头不一致）: 格式不同.xlsx", stdout)

    def test_merge_strict_exit_code(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "input"
            src.mkdir()
            write_xlsx(src / "一月.xlsx", [["日期", "金额"], ["2026-01-01", 100]])
            out = Path(tmp) / "合并结果.xlsx"

            code, _, _ = self.run_cli(["merge", str(src), str(out), "--strict"])
            self.assertEqual(code, 0)

            write_xlsx(src / "格式不同.xlsx", [["类别", "备注"], ["示例", "不同"]])
            code, _, _ = self.run_cli(["merge", str(src), str(out), "--strict"])
            self.assertNotEqual(code, 0)

    def test_rename_preview_then_apply_then_nothing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "a.txt"
            target.write_text("a", encoding="utf-8")

            code, stdout, _ = self.run_cli(["rename", tmp, "2026-"])
            self.assertEqual(code, 0)
            self.assertIn("以上 1 个文件只是预览", stdout)
            self.assertTrue(target.exists())

            code, stdout, _ = self.run_cli(["rename", tmp, "2026-", "--apply"])
            self.assertEqual(code, 0)
            self.assertIn("已执行改名 1 个文件", stdout)
            self.assertTrue((Path(tmp) / "2026-a.txt").exists())

            code, stdout, _ = self.run_cli(["rename", tmp, "2026-"])
            self.assertEqual(code, 0)
            self.assertIn("没有需要改名的文件", stdout)

    def test_rename_dash_prefix_with_separator(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / "a.txt").write_text("a", encoding="utf-8")

            code, stdout, _ = self.run_cli(["rename", tmp, "--", "-bak-"])

            self.assertEqual(code, 0)
            self.assertIn("a.txt -> -bak-a.txt", stdout)

    def test_rename_ext_and_log_undo_via_cli(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / "a.txt").write_text("a", encoding="utf-8")
            (Path(tmp) / "b.pdf").write_text("b", encoding="utf-8")
            log = str(Path(tmp) / "rename-log.json")

            code, stdout, _ = self.run_cli(
                ["rename", tmp, "2026-", "--ext", ".pdf", "--apply", "--log", log]
            )
            self.assertEqual(code, 0)
            self.assertTrue((Path(tmp) / "2026-b.pdf").exists())
            self.assertTrue((Path(tmp) / "a.txt").exists())

            code, stdout, _ = self.run_cli(["rename", "--undo", log])
            self.assertEqual(code, 0)
            self.assertIn("已还原 1 个文件", stdout)
            self.assertTrue((Path(tmp) / "b.pdf").exists())

    def test_missing_folder_returns_error_code(self) -> None:
        code, _, stderr = self.run_cli(["merge", "/不存在的文件夹", "out.xlsx"])
        self.assertEqual(code, 1)
        self.assertIn("错误", stderr)

        code, _, stderr = self.run_cli(["rename", "/不存在的文件夹", "2026-"])
        self.assertEqual(code, 1)
        self.assertIn("错误", stderr)


if __name__ == "__main__":
    unittest.main()
