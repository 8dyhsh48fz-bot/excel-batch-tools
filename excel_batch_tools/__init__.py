"""Excel 批量处理小工具：多表合并与文件批量改名。

公共接口通过 PEP 562 模块级 ``__getattr__`` 惰性导出：
``import excel_batch_tools`` 本身不导入 openpyxl，未安装 openpyxl 时
改名功能（rename）依然可用，只有合并（merge）需要该依赖。
"""

from __future__ import annotations

from typing import Any

__all__ = [
    "MergeResult",
    "RenameItem",
    "apply_renames",
    "merge_excel_files",
    "plan_renames",
]

__version__ = "0.1.0"

_LAZY_EXPORTS = {
    "MergeResult": ".merge",
    "merge_excel_files": ".merge",
    "RenameItem": ".rename",
    "apply_renames": ".rename",
    "plan_renames": ".rename",
}


def __getattr__(name: str) -> Any:
    module_name = _LAZY_EXPORTS.get(name)
    if module_name is None:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
    from importlib import import_module

    module = import_module(module_name, __name__)
    return getattr(module, name)


def __dir__() -> list[str]:
    return sorted(set(globals()) | set(__all__))
