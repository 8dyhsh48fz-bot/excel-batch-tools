"""支持 ``python -m excel_batch_tools ...`` 运行。"""

from __future__ import annotations

import sys

from .cli import main

if __name__ == "__main__":
    sys.exit(main())
