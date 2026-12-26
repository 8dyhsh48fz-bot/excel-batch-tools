"""命令行入口：merge / rename 两个子命令。

用法示例：
    python -m excel_batch_tools merge 输入文件夹 输出.xlsx
    python -m excel_batch_tools rename 文件夹 前缀          # 只预览
    python -m excel_batch_tools rename 文件夹 前缀 --apply  # 真正执行
"""

import argparse
import sys

from .merge import merge_excel_files
from .rename import apply_renames, plan_renames


def build_parser():
    parser = argparse.ArgumentParser(
        prog="excel-batch-tools",
        description="Excel 批量处理小工具：多表合并、文件批量改名。",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    merge_parser = subparsers.add_parser(
        "merge", help="把文件夹里表头相同的 .xlsx 合并成一张总表"
    )
    merge_parser.add_argument("src_dir", help="放 .xlsx 文件的输入文件夹")
    merge_parser.add_argument("out_file", help="合并结果输出路径，如 合并结果.xlsx")

    rename_parser = subparsers.add_parser(
        "rename", help="批量给文件加前缀改名（默认只预览）"
    )
    rename_parser.add_argument("folder", help="要改名的文件所在文件夹")
    rename_parser.add_argument("prefix", help="要加在文件名最前面的前缀，如 2026-")
    rename_parser.add_argument(
        "--apply",
        action="store_true",
        help="真正执行改名；不加此参数时只打印预览，不动任何文件",
    )
    return parser


def _run_merge(args):
    result = merge_excel_files(args.src_dir, args.out_file)
    print(
        f"合并 {len(result.merged_files)} 个文件，共 {result.row_count} 行"
        f" -> {result.output_file}"
    )
    if result.skipped_files:
        print("表头不一致已跳过:", ", ".join(result.skipped_files))
    return 0


def _run_rename(args):
    plan = plan_renames(args.folder, args.prefix)
    if not plan:
        print("没有需要改名的文件")
        return 0
    for item in plan:
        print(f"{item.old.name} -> {item.new.name}")
    if not args.apply:
        print("以上只是预览，确认后加 --apply 执行")
        return 0
    renamed, skipped = apply_renames(plan)
    print(f"已执行改名 {len(renamed)} 个文件")
    for item in skipped:
        print(f"目标已存在，已跳过：{item.new.name}")
    return 0


def main(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "merge":
            return _run_merge(args)
        return _run_rename(args)
    except ValueError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
