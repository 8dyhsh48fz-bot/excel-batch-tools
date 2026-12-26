"""命令行入口：merge / rename 两个子命令。

用法示例：
    python -m excel_batch_tools merge 输入文件夹 输出.xlsx
    python -m excel_batch_tools rename 文件夹 前缀          # 只预览
    python -m excel_batch_tools rename 文件夹 前缀 --apply  # 真正执行

merge 依赖 openpyxl，因此在子命令内部延迟导入；未安装 openpyxl 时
rename 子命令与 --version / --help 依然可用。
"""

from __future__ import annotations

import argparse
import sys
from typing import Optional, Sequence

from . import __version__
from .rename import apply_renames, plan_renames, undo_renames, write_rename_log


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel-batch-tools",
        description="Excel 批量处理小工具：多表合并、文件批量改名。",
    )
    parser.add_argument(
        "--version", action="version", version=f"%(prog)s {__version__}"
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    merge_parser = subparsers.add_parser(
        "merge", help="把文件夹里表头相同的 .xlsx 合并成一张总表"
    )
    merge_parser.add_argument("src_dir", help="放 .xlsx 文件的输入文件夹")
    merge_parser.add_argument("out_file", help="合并结果输出路径，如 合并结果.xlsx")
    merge_parser.add_argument(
        "--sheet",
        default=None,
        help="指定要合并的工作表名称或 1-based 序号（默认每个文件的 active sheet）",
    )
    merge_parser.add_argument(
        "--recursive",
        action="store_true",
        help="递归扫描子文件夹，来源列记录相对路径",
    )
    merge_parser.add_argument(
        "--strict",
        action="store_true",
        help="只要有文件被跳过（输出文件自身除外）就返回非零退出码，方便定时任务告警",
    )

    rename_parser = subparsers.add_parser(
        "rename", help="批量给文件加前缀改名（默认只预览）"
    )
    rename_parser.add_argument(
        "folder", nargs="?", help="要改名的文件所在文件夹（--undo 时可省略）"
    )
    rename_parser.add_argument(
        "prefix",
        nargs="?",
        help="要加在文件名最前面的前缀，如 2026-；前缀以 - 开头时先加 -- 分隔，如 rename 文件夹 -- -bak-",
    )
    rename_parser.add_argument(
        "--apply",
        action="store_true",
        help="真正执行改名；不加此参数时只打印预览，不动任何文件",
    )
    rename_parser.add_argument(
        "--ext",
        nargs="+",
        metavar="EXT",
        default=None,
        help="只处理这些扩展名的文件，如 --ext .xlsx .pdf（不区分大小写）",
    )
    rename_parser.add_argument(
        "--log",
        metavar="清单文件",
        default=None,
        help="与 --apply 一起使用：把实际改名映射记录到清单文件，之后可用 --undo 还原",
    )
    rename_parser.add_argument(
        "--undo",
        metavar="清单文件",
        default=None,
        help="按 --log 记录的清单反向还原改名（不覆盖已存在文件）",
    )
    return parser


def _run_merge(args: argparse.Namespace) -> int:
    from .merge import merge_excel_files

    result = merge_excel_files(
        args.src_dir, args.out_file, sheet=args.sheet, recursive=args.recursive
    )
    print(
        f"合并 {len(result.merged_files)} 个文件，共 {result.row_count} 行"
        f" -> {result.output_file}"
    )
    # 按跳过原因分组打印，保持首次出现的顺序
    grouped: dict[str, list[str]] = {}
    for name, reason in result.skipped_reasons.items():
        grouped.setdefault(reason, []).append(name)
    for reason, names in grouped.items():
        print(f"已跳过（{reason}）: {', '.join(names)}")
    if result.source_column != "来源文件":
        print(
            f"提示：原表头已有「来源文件」列，来源列已改名为「{result.source_column}」"
        )
    for warning in result.warnings:
        print(f"警告：{warning}", file=sys.stderr)

    if args.strict and any(
        reason != "输出文件自身" for reason in result.skipped_reasons.values()
    ):
        print("严格模式：存在被跳过的文件，返回非零退出码", file=sys.stderr)
        return 1
    return 0


def _print_skipped(skipped: list) -> None:
    for item in skipped:
        print(f"已跳过（目标已存在或源文件变化）：{item.old.name} -> {item.new.name}")


def _run_rename(args: argparse.Namespace, parser: argparse.ArgumentParser) -> int:
    if args.undo:
        restored, skipped = undo_renames(args.undo)
        for item in restored:
            print(f"{item.old.name} -> {item.new.name}")
        print(f"已还原 {len(restored)} 个文件")
        _print_skipped(skipped)
        return 0

    if not args.folder or args.prefix is None:
        parser.error("rename 需要提供文件夹和前缀（或使用 --undo 清单文件）")
    if args.log and not args.apply:
        parser.error("--log 需要与 --apply 一起使用")

    plan = plan_renames(args.folder, args.prefix, extensions=args.ext)
    if not plan:
        print("没有需要改名的文件")
        return 0
    for item in plan:
        print(f"{item.old.name} -> {item.new.name}")
    if not args.apply:
        print(f"以上 {len(plan)} 个文件只是预览，确认后加 --apply 执行")
        return 0
    renamed, skipped = apply_renames(plan)
    print(f"已执行改名 {len(renamed)} 个文件")
    _print_skipped(skipped)
    if args.log:
        write_rename_log(args.log, renamed)
        print(f"改名清单已记录：{args.log}（可用 --undo {args.log} 还原）")
    return 0


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "merge":
            return _run_merge(args)
        return _run_rename(args, parser)
    except (ValueError, RuntimeError, OSError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        return 130


if __name__ == "__main__":
    sys.exit(main())
