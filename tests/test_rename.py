"""rename 模块的单元测试：重点验证预览不动文件、执行不覆盖。"""

import tempfile
import unittest
from pathlib import Path

from excel_batch_tools.rename import apply_renames, plan_renames


class PlanAndApplyRenamesTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.folder = Path(self.tmp.name)
        (self.folder / "a.txt").write_text("a", encoding="utf-8")
        (self.folder / "b.txt").write_text("b", encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def test_plan_is_preview_only(self):
        plan = plan_renames(self.folder, "2026-")

        self.assertEqual(
            [(item.old.name, item.new.name) for item in plan],
            [("a.txt", "2026-a.txt"), ("b.txt", "2026-b.txt")],
        )
        # 预览阶段文件必须原封不动
        self.assertTrue((self.folder / "a.txt").exists())
        self.assertFalse((self.folder / "2026-a.txt").exists())

    def test_apply_actually_renames(self):
        renamed, skipped = apply_renames(plan_renames(self.folder, "2026-"))

        self.assertEqual(len(renamed), 2)
        self.assertEqual(skipped, [])
        self.assertTrue((self.folder / "2026-a.txt").exists())
        self.assertFalse((self.folder / "a.txt").exists())

    def test_apply_never_overwrites_existing_target(self):
        (self.folder / "2026-a.txt").write_text("已有文件", encoding="utf-8")

        renamed, skipped = apply_renames(plan_renames(self.folder, "2026-"))

        self.assertEqual([item.old.name for item in skipped], ["a.txt"])
        self.assertEqual(
            (self.folder / "2026-a.txt").read_text(encoding="utf-8"), "已有文件"
        )
        self.assertTrue((self.folder / "a.txt").exists())

    def test_already_prefixed_files_are_skipped(self):
        apply_renames(plan_renames(self.folder, "2026-"))

        # 第二次再跑不应出现双前缀
        self.assertEqual(plan_renames(self.folder, "2026-"), [])

    def test_raises_when_folder_missing(self):
        with self.assertRaises(ValueError):
            plan_renames(self.folder / "不存在", "2026-")


if __name__ == "__main__":
    unittest.main()
