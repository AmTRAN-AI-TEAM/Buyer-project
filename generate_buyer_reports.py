#!/usr/bin/env python3
"""由 DPS / PP / CTB 來源資料自動生成買方報表。

以原始資料 (DPS 來源工作表、PP 樞紐快取、BOM1 / open po / Shortage)
為唯一數值來源，重建輸出檔並放在 output/ 資料夾。

# 用法::
cd ~/buyer-reports
source .venv/bin/activate
python generate_buyer_reports.py

# 只執行 AVTC 或 RAKEN
python generate_buyer_reports.py --customer AVTC
python generate_buyer_reports.py --customer RAKEN

# 指定其他輸入根資料夾；該資料夾內需有 AVTC/ 或 RAKEN/ 子資料夾
python generate_buyer_reports.py \
    --customer AVTC \
    --input-dir ~/buyer-reports/input \
    --out-dir ~/buyer-reports/output

# 額外與人工整理版逐格對帳
python generate_buyer_reports.py --customer AVTC --compare

# 明確指定 DPS / PP 檔案
python generate_buyer_reports.py --dps A.xlsx --pp B.xlsx --out-dir /tmp/out

"""

from __future__ import annotations

import sys

from buyer_reports.runner import main


if __name__ == "__main__":
    sys.exit(main())
