"""不安装包也能直接跑的入口：python main.py merge/rename ...

等价于 ``python -m excel_batch_tools ...``，逻辑都在 excel_batch_tools 包里。
"""

from __future__ import annotations

import sys

from excel_batch_tools.cli import main

if __name__ == "__main__":
    sys.exit(main())
