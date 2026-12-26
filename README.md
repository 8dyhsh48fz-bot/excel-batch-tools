# excel-batch-tools

把一堆表头相同的 Excel 表一键合并成一张总表、批量给文件加前缀改名——不用再打开 Excel 逐个复制粘贴，也不用一个个手动重命名。

*A small CLI for Excel merge and batch rename, built on openpyxl, with dry-run preview by default.*

[![CI](https://github.com/8dyhsh48fz-bot/excel-batch-tools/actions/workflows/ci.yml/badge.svg)](https://github.com/8dyhsh48fz-bot/excel-batch-tools/actions/workflows/ci.yml)
![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-blue)
![License: MIT](https://img.shields.io/badge/License-MIT-green)
![openpyxl >=3.1](https://img.shields.io/badge/openpyxl-%3E%3D3.1-orange)

| 常见痛点 | 本工具的处理方式 |
| --- | --- |
| 有个文件表头不一样，合并后整表错列 | 表头不一致的文件自动跳过并按原因分组提示，绝不硬混 |
| 合并完不知道哪行数据来自哪个文件 | 每行末尾自动追加「来源文件」列（原表已有同名列时自动避让为「来源文件_2」） |
| 文件夹里有 Excel 锁文件（~$ 开头）或损坏的表，一合并就崩 | 锁文件、空文件、损坏文件逐个跳过并记录原因，其余文件照常合并 |
| 批量改名怕覆盖已有文件、连跑两次变双前缀 | 默认 dry-run 只预览；执行时目标已存在就跳过、绝不覆盖；已带前缀的不再重复加 |

## 适用场景

- 每月/每周收到多份结构相同的报表（一月.xlsx、二月.xlsx……），要汇总成一张总表再做统计；
- 一批文件需要统一加日期或项目前缀归档（如 `2026-报告.docx`），改之前想先看对照表；
- 只想批量改名、不想装任何第三方库：`rename` 子命令零第三方依赖，未安装 openpyxl 也能用。

## 安装

需要 Python 3.9 或更高版本。

```bash
git clone https://github.com/8dyhsh48fz-bot/excel-batch-tools.git
cd excel-batch-tools
```

推荐用虚拟环境隔离依赖：

```bash
python -m venv .venv
# macOS / Linux 激活：
source .venv/bin/activate
# Windows PowerShell 激活：
.venv\Scripts\Activate.ps1
```

两种安装方式二选一：

```bash
# 方式一：安装为命令，之后直接用 excel-batch-tools
pip install -e .

# 方式二：只装依赖，用模块方式运行
pip install -r requirements.txt
python -m excel_batch_tools --help
# 或不安装包直接跑入口脚本
python main.py --help
```

唯一第三方依赖是 [openpyxl](https://openpyxl.readthedocs.io/)（>=3.1，读写 `.xlsx`），且只有 `merge` 子命令需要它。

## 快速体验（30 秒）

仓库不附带二进制示例文件，用脚本一键生成三个示例表（一月、二月表头相同，格式不同表头不同）：

```bash
python examples/make_samples.py
python -m excel_batch_tools merge examples/sample_data 合并结果.xlsx
```

真实输出：

```text
合并 2 个文件，共 3 行 -> 合并结果.xlsx
已跳过（表头不一致）: 格式不同.xlsx
```

打开 `合并结果.xlsx`（工作表名「合并结果」，首行已自动冻结），内容为：

| 日期 | 金额 | 来源文件 |
| --- | --- | --- |
| 2026-01-01 | 100 | 一月.xlsx |
| 2026-01-02 | 200 | 一月.xlsx |
| 2026-02-01 | 300 | 二月.xlsx |

## 用法

```bash
excel-batch-tools --version
excel-batch-tools --help
excel-batch-tools merge --help
excel-batch-tools rename --help
```

（未用方式一安装时，把 `excel-batch-tools` 换成 `python -m excel_batch_tools` 或 `python main.py`，效果相同。）

### 多表合并 merge

```bash
excel-batch-tools merge 输入文件夹 合并结果.xlsx
```

可选参数：

- `--sheet 名称或序号`：指定每个文件要合并的工作表（名称或 1-based 序号），默认取 active sheet；
- `--recursive`：递归扫描子文件夹，来源列记录相对输入目录的路径（如 `子文件夹/二月.xlsx`），防止重名文件混淆；
- `--strict`：只要有文件被跳过（输出文件自身除外）就返回非零退出码，方便放进定时任务里告警。

安全与边界保障：

- 以第一个非空文件的首行非空行作标准表头，表头首尾空格与尾随空单元格会自动标准化；
- 空文件、表头不一致、损坏文件、Excel 临时锁文件（~$ 开头）逐个跳过，并按原因分组打印，如 `已跳过（空文件）: 空.xlsx`；
- 全空行（含纯空白字符串行）自动忽略；数据行按表头宽度补齐或截断（截断非空内容时给出警告），来源列永远不错位；
- 输出文件放在输入文件夹里也没关系，连跑两次不会把自己吞进去；
- 结果先写临时文件再原子替换，写入失败（如正被 Excel 打开）不会留下写了一半的文件。

### 文件批量改名 rename

先预览（dry-run，不动任何文件），末尾会显示数量：

```bash
excel-batch-tools rename 目标文件夹 2026-
```

```text
报告.docx -> 2026-报告.docx
照片.jpg -> 2026-照片.jpg
以上 2 个文件只是预览，确认后加 --apply 执行
```

确认无误后真正执行；加 `--log` 记录清单，之后可一键还原：

```bash
excel-batch-tools rename 目标文件夹 2026- --apply --log rename-log.json
excel-batch-tools rename --undo rename-log.json
```

其他用法：

- `--ext .xlsx .pdf`：只处理这些扩展名的文件（不区分大小写）；
- 前缀以 `-` 开头时先加 `--` 分隔：`excel-batch-tools rename 目标文件夹 -- -bak-`。

安全与边界保障：

- 目标文件已存在、源文件在预览后被删等情况一律跳过并提示，绝不覆盖；
- 已带该前缀的文件不会重复加前缀；隐藏文件、~$ 锁文件、Thumbs.db、desktop.ini 和子目录自动跳过；
- 前缀做合法性校验：不能为空、不能含 `<>:"/\|?*` 等非法字符、不能以 `.` 开头；
- `--log` 清单为 JSON 格式（记录每条旧路径 -> 新路径），`--undo` 还原时同样不覆盖已存在文件。

## 常见问题（FAQ）

- **路径带中文或空格报错？** 给路径加双引号，如 `excel-batch-tools merge "我的 报表" "合并 结果.xlsx"`。
- **公式单元格合并后是空的？** 本工具以 `data_only=True` 读取公式的缓存计算值；如果文件由程序生成、从未被 Excel 打开保存过，就没有缓存值，读出来为空。先用 Excel 打开保存一次再合并。
- **支持旧版 `.xls` 吗？** 不支持，只处理 `.xlsx`（含大写 `.XLSX`）。请先另存为 `.xlsx`。
- **Windows 终端报编码错 / 中文乱码？** 先执行 `set PYTHONUTF8=1`（PowerShell：`$env:PYTHONUTF8=1`）再运行。
- **子文件夹里的表没被合并？** 默认只扫描第一层，加 `--recursive` 才会递归子文件夹。

## 项目结构

```text
excel-batch-tools/
├── excel_batch_tools/     # 源码包
│   ├── __init__.py        # PEP 562 惰性导出，未装 openpyxl 也能 import
│   ├── merge.py           # 多表合并逻辑（openpyxl 延迟导入）
│   ├── rename.py          # 批量改名逻辑（计划与执行分离、清单还原）
│   └── cli.py             # 命令行入口（argparse 子命令）
├── examples/
│   └── make_samples.py    # 生成示例 Excel 的脚本
├── tests/                 # 单元测试（unittest）
├── .github/workflows/
│   └── ci.yml             # GitHub Actions：多系统多版本矩阵测试
├── main.py                # 不安装包也能直接跑的入口
├── pyproject.toml         # PEP 621 打包配置与命令入口
├── requirements.txt
└── LICENSE
```

## 运行测试

```bash
# 全量测试（需要 openpyxl）
python -m unittest discover -s tests -v

# 改名测试不依赖 openpyxl，未安装时也能单独跑
python -m unittest tests.test_rename -v
```

CI 在 Ubuntu / Windows × Python 3.9 / 3.11 / 3.12 矩阵上运行，并专门验证未安装 openpyxl 时改名功能可用。

## 后续可拓展方向

- `merge --sheet` 已支持指定工作表，后续可支持多工作表分别合并；
- `rename` 可增加按序号编号（001、002……）与正则替换模式；
- 合并结果可支持追加到已有总表而非每次重建。

## License

[MIT](LICENSE)
