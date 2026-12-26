"""批量给文件夹里的文件加前缀改名。

安全设计：先「计划」再「执行」两步分开。
- plan_renames 只算出旧名 -> 新名的对照表，不动任何文件（预览）；
- apply_renames 才真正改名，且目标文件已存在时跳过、绝不覆盖；
- 已经带该前缀的文件不再重复加前缀，避免连跑两次变成双前缀。
"""

from dataclasses import dataclass
from pathlib import Path


@dataclass
class RenameItem:
    """一条改名计划：old 改成 new。"""

    old: Path
    new: Path


def plan_renames(folder, prefix):
    """算出改名计划（不执行），返回 RenameItem 列表。

    只处理文件夹第一层的文件，不递归子文件夹；隐藏文件（以 . 开头）跳过。
    """
    folder_path = Path(folder)
    if not folder_path.is_dir():
        raise ValueError(f"文件夹不存在：{folder_path}")
    if not prefix:
        raise ValueError("前缀不能为空")

    plan = []
    for path in sorted(folder_path.iterdir()):
        if not path.is_file() or path.name.startswith("."):
            continue
        if path.name.startswith(prefix):
            continue
        plan.append(RenameItem(old=path, new=path.with_name(f"{prefix}{path.name}")))
    return plan


def apply_renames(plan):
    """执行改名计划，返回 (已改名列表, 因目标已存在而跳过的列表)。"""
    renamed = []
    skipped = []
    for item in plan:
        if item.new.exists():
            skipped.append(item)
            continue
        item.old.rename(item.new)
        renamed.append(item)
    return renamed, skipped
