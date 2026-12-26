"""批量给文件夹里的文件加前缀改名。

安全设计：先「计划」再「执行」两步分开。
- plan_renames 只算出旧名 -> 新名的对照表，不动任何文件（预览 / dry-run）；
- apply_renames 才真正改名，且目标文件已存在时跳过、绝不覆盖；
- 已经带该前缀的文件不再重复加前缀，避免连跑两次变成双前缀；
- 执行时可把改名映射记入清单文件，之后用 undo_renames 安全还原。
"""

from __future__ import annotations

import errno
import json
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Optional, Union

_ILLEGAL_PREFIX_CHARS = set('<>:"/\\|?*')
_SYSTEM_FILES = {"thumbs.db", "desktop.ini"}
# 不支持硬链接时回退到普通 rename 的 errno
_LINK_FALLBACK_ERRNOS = {
    errno.EXDEV,
    errno.EPERM,
    errno.EINVAL,
    getattr(errno, "EOPNOTSUPP", -1),
    getattr(errno, "ENOTSUP", -1),
}


@dataclass(frozen=True)
class RenameItem:
    """一条改名计划：old 改成 new。"""

    old: Path
    new: Path


def validate_prefix(prefix: str) -> str:
    """校验前缀合法性，不合法抛 ValueError，合法原样返回。"""
    if not prefix or not prefix.strip():
        raise ValueError("前缀不能为空")
    if prefix.startswith("."):
        raise ValueError("前缀不能以 . 开头（会把文件变成隐藏文件）")
    for ch in prefix:
        if ch in _ILLEGAL_PREFIX_CHARS or ord(ch) < 32:
            raise ValueError(f"前缀包含非法字符：{ch!r}")
    return prefix


def _normalize_extensions(
    extensions: Optional[Iterable[str]],
) -> Optional[set[str]]:
    if extensions is None:
        return None
    normalized = set()
    for ext in extensions:
        ext = ext.strip().lower()
        if not ext:
            continue
        normalized.add(ext if ext.startswith(".") else f".{ext}")
    return normalized or None


def plan_renames(
    folder: Union[str, Path],
    prefix: str,
    extensions: Optional[Iterable[str]] = None,
) -> list[RenameItem]:
    """算出改名计划（不执行），返回 RenameItem 列表。

    只处理文件夹第一层的文件，不递归子文件夹；隐藏文件（以 . 开头）、
    Office 临时锁文件（~$ 开头）和系统文件（Thumbs.db、desktop.ini）跳过。
    ``extensions`` 可限定扩展名，如 [".xlsx", ".pdf"]，不区分大小写。
    """
    folder_path = Path(folder)
    if not folder_path.exists():
        raise ValueError(f"文件夹不存在：{folder_path}")
    if not folder_path.is_dir():
        raise ValueError(f"输入不是文件夹：{folder_path}")
    validate_prefix(prefix)
    allowed = _normalize_extensions(extensions)

    plan: list[RenameItem] = []
    planned_targets: set[str] = set()
    for path in sorted(folder_path.iterdir(), key=lambda p: p.name.lower()):
        if not path.is_file():
            continue
        if path.name.startswith(".") or path.name.startswith("~$"):
            continue
        if path.name.lower() in _SYSTEM_FILES:
            continue
        if allowed is not None and path.suffix.lower() not in allowed:
            continue
        if path.name.startswith(prefix):
            continue
        target = path.with_name(f"{prefix}{path.name}")
        target_key = os.path.normcase(str(target))
        if target_key in planned_targets:
            continue
        planned_targets.add(target_key)
        plan.append(RenameItem(old=path, new=target))
    return plan


def _rename_one(item: RenameItem) -> bool:
    """执行单条改名；成功返回 True，应跳过返回 False。绝不覆盖已有文件。"""
    if item.old == item.new:
        return False
    if not (item.old.exists() or item.old.is_symlink()):
        return False
    if item.new.exists() or item.new.is_symlink():
        return False

    if os.name == "nt":
        try:
            item.old.rename(item.new)
        except (FileExistsError, FileNotFoundError):
            return False
        return True

    # POSIX：先硬链接再删旧名，目标在竞态下被占用时 link 会失败而非覆盖
    try:
        os.link(item.old, item.new)
    except FileExistsError:
        return False
    except FileNotFoundError:
        return False
    except OSError as exc:
        if exc.errno not in _LINK_FALLBACK_ERRNOS:
            raise
        if item.new.exists() or item.new.is_symlink():
            return False
        try:
            item.old.rename(item.new)
        except (FileExistsError, FileNotFoundError):
            return False
        return True
    try:
        item.old.unlink()
    except OSError:
        # 删旧名失败则回滚新链接，避免同一文件出现两份
        try:
            item.new.unlink()
        except OSError:
            pass
        return False
    return True


def apply_renames(
    plan: Iterable[RenameItem],
) -> tuple[list[RenameItem], list[RenameItem]]:
    """执行改名计划，返回 (已改名列表, 跳过的列表)。

    目标已存在、源文件已消失、old 与 new 相同等情况记入跳过，绝不覆盖。
    """
    renamed: list[RenameItem] = []
    skipped: list[RenameItem] = []
    for item in plan:
        if _rename_one(item):
            renamed.append(item)
        else:
            skipped.append(item)
    return renamed, skipped


def write_rename_log(log_path: Union[str, Path], renamed: Iterable[RenameItem]) -> Path:
    """把实际完成的改名映射写入 JSON 清单，供 undo_renames 还原。"""
    path = Path(log_path)
    payload = {
        "version": 1,
        "renames": [
            {"old": str(item.old), "new": str(item.new)} for item in renamed
        ],
    }
    path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    return path


def undo_renames(
    log_path: Union[str, Path],
) -> tuple[list[RenameItem], list[RenameItem]]:
    """按清单反向还原改名，返回 (已还原列表, 跳过的列表)，绝不覆盖。"""
    path = Path(log_path)
    if not path.is_file():
        raise ValueError(f"清单文件不存在：{path}")
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
        entries = payload["renames"]
        plan = [
            RenameItem(old=Path(entry["new"]), new=Path(entry["old"]))
            for entry in reversed(entries)
        ]
    except (ValueError, KeyError, TypeError) as exc:
        raise ValueError(f"清单文件格式不正确：{path}") from exc
    return apply_renames(plan)
