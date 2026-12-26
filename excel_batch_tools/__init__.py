"""Excel 批量处理小工具：多表合并与文件批量改名。"""

from .merge import MergeResult, merge_excel_files
from .rename import RenameItem, apply_renames, plan_renames

__all__ = [
    "MergeResult",
    "RenameItem",
    "apply_renames",
    "merge_excel_files",
    "plan_renames",
]

__version__ = "0.1.0"
