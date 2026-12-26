"""rename 模块的单元测试：重点验证预览不动文件、执行不覆盖。

本文件不依赖 openpyxl，未安装 openpyxl 时也应能独立运行：
    python -m unittest tests.test_rename -v
"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from excel_batch_tools.rename import (
    RenameItem,
    apply_renames,
    plan_renames,
    undo_renames,
    validate_prefix,
    write_rename_log,
)


class PlanAndApplyRenamesTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.folder = Path(self.tmp.name)
        (self.folder / "a.txt").write_text("a", encoding="utf-8")
        (self.folder / "b.txt").write_text("b", encoding="utf-8")

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_plan_is_preview_only(self) -> None:
        plan = plan_renames(self.folder, "2026-")

        self.assertEqual(
            [(item.old.name, item.new.name) for item in plan],
            [("a.txt", "2026-a.txt"), ("b.txt", "2026-b.txt")],
        )
        # 预览阶段文件必须原封不动
        self.assertTrue((self.folder / "a.txt").exists())
        self.assertFalse((self.folder / "2026-a.txt").exists())

    def test_chinese_and_space_in_path(self) -> None:
        folder = self.folder / "中文 文件夹"
        folder.mkdir()
        (folder / "报告.docx").write_text("x", encoding="utf-8")

        renamed, skipped = apply_renames(plan_renames(folder, "2026-"))

        self.assertEqual(len(renamed), 1)
        self.assertEqual(skipped, [])
        self.assertTrue((folder / "2026-报告.docx").exists())

    def test_apply_actually_renames(self) -> None:
        renamed, skipped = apply_renames(plan_renames(self.folder, "2026-"))

        self.assertEqual(len(renamed), 2)
        self.assertEqual(skipped, [])
        self.assertTrue((self.folder / "2026-a.txt").exists())
        self.assertFalse((self.folder / "a.txt").exists())

    def test_apply_never_overwrites_existing_target(self) -> None:
        (self.folder / "2026-a.txt").write_text("已有文件", encoding="utf-8")

        renamed, skipped = apply_renames(plan_renames(self.folder, "2026-"))

        self.assertEqual([item.old.name for item in skipped], ["a.txt"])
        self.assertEqual(
            (self.folder / "2026-a.txt").read_text(encoding="utf-8"), "已有文件"
        )
        self.assertTrue((self.folder / "a.txt").exists())

    def test_already_prefixed_files_are_skipped(self) -> None:
        apply_renames(plan_renames(self.folder, "2026-"))

        # 第二次再跑不应出现双前缀
        self.assertEqual(plan_renames(self.folder, "2026-"), [])

    def test_skips_hidden_lock_system_files_and_subdirs(self) -> None:
        (self.folder / ".hidden").write_text("x", encoding="utf-8")
        (self.folder / "~$临时.xlsx").write_text("x", encoding="utf-8")
        (self.folder / "Thumbs.db").write_text("x", encoding="utf-8")
        (self.folder / "desktop.ini").write_text("x", encoding="utf-8")
        (self.folder / "子目录").mkdir()
        (self.folder / "子目录" / "c.txt").write_text("c", encoding="utf-8")

        plan = plan_renames(self.folder, "2026-")

        self.assertEqual(
            [item.old.name for item in plan], ["a.txt", "b.txt"]
        )

    def test_source_deleted_between_plan_and_apply(self) -> None:
        plan = plan_renames(self.folder, "2026-")
        (self.folder / "a.txt").unlink()

        renamed, skipped = apply_renames(plan)

        self.assertEqual([item.old.name for item in renamed], ["b.txt"])
        self.assertEqual([item.old.name for item in skipped], ["a.txt"])

    def test_old_equals_new_is_skipped_not_crash(self) -> None:
        item = RenameItem(old=self.folder / "a.txt", new=self.folder / "a.txt")

        renamed, skipped = apply_renames([item])

        self.assertEqual(renamed, [])
        self.assertEqual(skipped, [item])
        self.assertTrue((self.folder / "a.txt").exists())

    def test_invalid_prefixes_rejected(self) -> None:
        for bad in ["", "   ", "2026/01-", "2026\\01-", "a:b", "a*b", ".hid"]:
            with self.subTest(prefix=bad):
                with self.assertRaises(ValueError):
                    validate_prefix(bad)
                with self.assertRaises(ValueError):
                    plan_renames(self.folder, bad)

    def test_raises_when_folder_missing(self) -> None:
        with self.assertRaises(ValueError):
            plan_renames(self.folder / "不存在", "2026-")

    def test_raises_when_input_is_file(self) -> None:
        with self.assertRaises(ValueError):
            plan_renames(self.folder / "a.txt", "2026-")

    def test_extensions_filter(self) -> None:
        (self.folder / "表.XLSX").write_text("x", encoding="utf-8")
        (self.folder / "文档.pdf").write_text("x", encoding="utf-8")

        plan = plan_renames(self.folder, "2026-", extensions=[".xlsx", "pdf"])

        self.assertEqual(
            sorted(item.old.name for item in plan), ["文档.pdf", "表.XLSX"]
        )

    def test_log_and_undo_roundtrip(self) -> None:
        renamed, _ = apply_renames(plan_renames(self.folder, "2026-"))
        log = self.folder / "rename-log.json"
        write_rename_log(log, renamed)

        restored, skipped = undo_renames(log)

        self.assertEqual(len(restored), 2)
        self.assertEqual(skipped, [])
        self.assertTrue((self.folder / "a.txt").exists())
        self.assertTrue((self.folder / "b.txt").exists())
        self.assertFalse((self.folder / "2026-a.txt").exists())

    def test_undo_never_overwrites_existing(self) -> None:
        renamed, _ = apply_renames(plan_renames(self.folder, "2026-"))
        log = self.folder / "rename-log.json"
        write_rename_log(log, renamed)
        # 还原目标已被新文件占用时应跳过，不覆盖
        (self.folder / "a.txt").write_text("新文件", encoding="utf-8")

        restored, skipped = undo_renames(log)

        self.assertEqual([item.new.name for item in skipped], ["a.txt"])
        self.assertEqual(
            (self.folder / "a.txt").read_text(encoding="utf-8"), "新文件"
        )
        self.assertTrue((self.folder / "2026-a.txt").exists())

    def test_undo_missing_log_raises(self) -> None:
        with self.assertRaises(ValueError):
            undo_renames(self.folder / "不存在.json")


if __name__ == "__main__":
    unittest.main()
