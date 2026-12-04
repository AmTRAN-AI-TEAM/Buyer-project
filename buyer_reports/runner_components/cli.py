"""Command-line argument definitions for Buyer Reports."""

from __future__ import annotations

import argparse
from pathlib import Path

from ..common import parse_date_arg


def parse_customer_arg(value: str) -> str:
    """Normalize the CLI customer selector while accepting upper-case input."""
    customer = value.strip().casefold()
    if customer not in {"avtc", "raken"}:
        raise argparse.ArgumentTypeError("--customer 只能是 AVTC 或 RAKEN")
    return customer


def build_parser(project_root: Path) -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="由 DPS / PP / CTB 原始資料生成買方報表（數值一律以原始檔為準）。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("--input-dir", type=Path, default=project_root / "input", help="輸入資料夾")
    parser.add_argument("--out-dir", type=Path, default=project_root / "output", help="輸出資料夾（不存在會自動建立）")
    parser.add_argument(
        "--customer", type=parse_customer_arg, default=None, metavar="AVTC|RAKEN",
        help="只處理指定工廠；省略時處理所有有輸入資料的工廠",
    )
    parser.add_argument(
        "--avtc-mode", choices=("dps-pp", "ctb"), default=None,
        help="AVTC 報表模式：dps-pp 產出 DPS/PP/DPS+PP，ctb 只由 CTB 版型排程並產出 CTB/ETA；省略時由介面選擇",
    )
    parser.add_argument(
        "--raken-mode", choices=("dps-pp", "ctb"), default=None,
        help="RAKEN 報表模式：dps-pp 產出 DPS/PP/DPS+PP，ctb 直接由 RAKEN CTB 原檔排程；省略時由介面選擇",
    )
    parser.add_argument("--dps", type=Path, default=None, help="DPS 來源檔；省略時於輸入資料夾自動尋找")
    parser.add_argument("--pp", type=Path, default=None, help="PP 來源檔；省略時於輸入資料夾自動尋找")
    parser.add_argument("--skip-dps", action="store_true", help="不產生 DPS 報表")
    parser.add_argument("--skip-pp", action="store_true", help="不產生 PP 報表")
    parser.add_argument("--skip-dps-pp", action="store_true", help="不產生 DPS+PP 報表")
    parser.add_argument("--skip-ctb", action="store_true", help="不產生 CTB 報表")
    parser.add_argument("--include-star-parts", action="store_true", help="保留結尾帶 * 的 DPS 料號（預設排除，與人工整理規則一致）")
    parser.add_argument("--dps-tail-cutoff", default="auto", help="DPS 末欄彙總桶起始日：auto / none / YYYY-MM-DD")
    parser.add_argument("--pp-plan", default="Production Input", help="PP 的 Plan 篩選值")
    parser.add_argument("--pp-start-week", default="auto", help="PP 起始週：auto（依報表日推算）或週數")
    parser.add_argument("--pp-base-year", default=None, help="PP 主年度兩位數（例 26）；省略時依報表日判斷")
    parser.add_argument("--pp-report-date", type=parse_date_arg, default=None, help="PP 報表基準日；省略時取樞紐快取的更新日期")
    parser.add_argument("--dps-pp-current-week", default="auto", help="DPS+PP 目前週：auto（依執行日推算；週五提前用下一週）或週數")
    parser.add_argument("--raken-dps-pp-weeks", type=int, choices=(2, 3, 4), default=None, help="RAKEN DPS+PP 的 DPS 保留週數（含本週）；省略時依 INI，Windows exe 會跳出選擇視窗")
    parser.add_argument("--compare", action="store_true", help="與來源檔內既有的人工整理版逐格對帳並列出差異")
    parser.add_argument("--quiet", action="store_true", help="只輸出錯誤訊息")
    parser.add_argument("--no-pause", action="store_true", help="Windows exe 模式下完成後不等待按 Enter")
    return parser
