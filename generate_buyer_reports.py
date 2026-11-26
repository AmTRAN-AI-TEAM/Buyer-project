#!/usr/bin/env python3
"""由 DPS / PP / CTB 來源資料自動生成買方報表。

以原始資料 (DPS 來源工作表、PP 樞紐快取、BOM1 / open po / Shortage)
為唯一數值來源，重建輸出檔並放在 output/ 資料夾。

用法::

    cd ~/buyer-reports
    source .venv/bin/activate
    python -m pip install -r requirements.txt
    python generate_buyer_reports.py --customer AVTC

詳見 README.md。
"""

from __future__ import annotations

import sys

from buyer_reports.runner import main


if __name__ == "__main__":
    sys.exit(main())
