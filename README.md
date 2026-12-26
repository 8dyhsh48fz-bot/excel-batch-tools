# excel-batch-tools

两个解决日常重复劳动的 Python 小工具：把一堆 Excel 表合并成一张总表，以及批量给文件加前缀改名。命令行操作，不需要打开 Excel 手工复制粘贴。

## 功能

### 1. 多表合并（merge）

- 把一个文件夹里的所有 `.xlsx` 文件按相同表头合并成一张总表；
- 以第一个文件的第一行作为标准表头，**表头不一致的文件自动跳过并打印提示**，不会把不同结构的数据硬混在一起；
- 每行数据末尾自动追加「来源文件」一列，合并后也能追溯这行来自哪个文件；
- 全空的数据行自动忽略。

### 2. 文件批量改名（rename）

- 给文件夹里所有文件批量加上统一前缀（如 `2026-`）；
- **默认只预览**：先打印「旧名 -> 新名」对照表，不动任何文件；确认无误后加 `--apply` 才真正执行，防止手滑；
- 目标文件已存在时跳过、绝不覆盖；已经带该前缀的文件不会重复加前缀。

## 安装

需要 Python 3.9 或更高版本。克隆或下载本仓库后，在仓库根目录执行：

```bash
pip install -r requirements.txt
```

唯一依赖是 [openpyxl](https://openpyxl.readthedocs.io/)（读写 `.xlsx` 文件）。

## 用法

在仓库根目录运行，两种写法等价：`python -m excel_batch_tools ...` 或 `python main.py ...`。查看帮助：

```bash
python -m excel_batch_tools --help
python -m excel_batch_tools merge --help
python -m excel_batch_tools rename --help
```

### 多表合并

```bash
python -m excel_batch_tools merge 输入文件夹 合并结果.xlsx
```

输出示例：

```text
合并 2 个文件，共 3 行 -> 合并结果.xlsx
表头不一致已跳过: 格式不同.xlsx
```

合并结果中每行末尾多一列来源文件，例如：

| 日期 | 金额 | 来源文件 |
| --- | --- | --- |
| 2026-01-01 | 100 | 一月.xlsx |
| 2026-01-02 | 200 | 一月.xlsx |
| 2026-02-01 | 300 | 二月.xlsx |

### 文件批量改名

先预览（不动文件）：

```bash
python -m excel_batch_tools rename 目标文件夹 2026-
```

```text
报告.docx -> 2026-报告.docx
照片.jpg -> 2026-照片.jpg
以上只是预览，确认后加 --apply 执行
```

确认无误后真正执行：

```bash
python -m excel_batch_tools rename 目标文件夹 2026- --apply
```

## 快速体验（示例数据）

仓库不附带二进制示例文件，用脚本一键生成：

```bash
python examples/make_samples.py
python -m excel_batch_tools merge examples/sample_data 合并结果.xlsx
```

示例包含两个表头相同的文件（一月、二月）和一个表头不同的文件，合并时会看到后者被自动跳过并提示。

## 项目结构

```text
excel-batch-tools/
├── excel_batch_tools/     # 源码包
│   ├── merge.py           # 多表合并逻辑
│   ├── rename.py          # 批量改名逻辑（计划与执行分离）
│   └── cli.py             # 命令行入口（argparse 子命令）
├── examples/
│   └── make_samples.py    # 生成示例 Excel 的脚本
├── tests/                 # 单元测试（unittest）
├── main.py                # 不安装包也能直接跑的入口
└── requirements.txt
```

## 运行测试

```bash
python -m unittest discover -s tests -v
```

测试覆盖：相同表头合并与来源标注、表头不一致跳过、空行忽略、改名预览不动文件、执行不覆盖已有文件、重复运行不叠加前缀、命令行子命令与错误处理。

## 说明与限制

- 合并只读取每个文件的第一个工作表（active sheet），且只处理输入文件夹第一层的 `.xlsx` 文件，不递归子文件夹；
- 改名只处理文件夹第一层的文件，不递归子文件夹，隐藏文件（以 `.` 开头）会跳过；
- 合并时公式单元格取其计算结果值（data_only 读取），不保留原文件样式。
