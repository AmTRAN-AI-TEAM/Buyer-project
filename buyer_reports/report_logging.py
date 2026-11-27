"""Report-run summaries and DPS cutoff helpers.

These functions only format run information or inspect DPS headers.  Keeping
them outside the orchestration module makes the workflow code easier to scan
without changing the report-generation calls.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Sequence

from openpyxl import load_workbook

from .common import (
    clean_number,
    first_sheet_matching_keywords,
    header_date,
    log,
    parse_date_arg,
    warn,
)
from .dps import (
    DPS_PART_NUMBER_HEADERS,
    DPS_SOURCE_SHEET_KEYWORDS,
    detect_dps_tail_cutoff,
    find_dps_header,
)


def log_path_label(paths: Sequence[Path]) -> str:
    return "、".join(str(path) for path in paths)


def log_dropped_zero_dps_rows(rows: Sequence[dict]) -> None:
    if not rows:
        return
    log(f"  已略過 0 數量 DPS 列：{len(rows)} 列")
    for item in rows[:20]:
        source = item.get("source")
        source_name = source.name if isinstance(source, Path) else str(source)
        log(f"      - {source_name} row {item['row']}：{item['part_number']}")
    if len(rows) > 20:
        log(f"      ...（其餘 {len(rows) - 20} 列省略）")


def log_trimmed_trailing_zero_dates(dates: Sequence[dt.date], label: str = "DPS") -> None:
    if not dates:
        return
    if len(dates) == 1:
        log(f"  {label} 尾端空白日期欄：已略過 1 欄（{dates[0]}）")
    else:
        log(
            f"  {label} 尾端空白日期欄：已略過 {len(dates)} 欄"
            f"（{dates[0]} ~ {dates[-1]}）"
        )


def resolve_dps_tail_cutoff(
    dps_path: Path,
    tail_cutoff_arg: str,
    sheet_keywords: Sequence[str] = DPS_SOURCE_SHEET_KEYWORDS,
    part_number_headers: Sequence[str] = DPS_PART_NUMBER_HEADERS,
) -> dt.date | None:
    if tail_cutoff_arg.lower() == "none":
        return None
    if tail_cutoff_arg.lower() == "auto":
        wb = load_workbook(dps_path, data_only=True)
        try:
            ws = first_sheet_matching_keywords(wb, sheet_keywords)
            header_row, _pn_col, _pn_header = find_dps_header(ws, part_number_headers)
            dates = [d for d in (header_date(c) for c in ws[header_row]) if d]
            max_date = max(dates) if dates else None
        finally:
            wb.close()
        return detect_dps_tail_cutoff(dps_path, max_date) if max_date else None
    return parse_date_arg(tail_cutoff_arg)


def resolve_dps_tail_cutoff_for_paths(
    dps_paths: Sequence[Path],
    args,
    sheet_keywords: Sequence[str] = DPS_SOURCE_SHEET_KEYWORDS,
    part_number_headers: Sequence[str] = DPS_PART_NUMBER_HEADERS,
) -> dt.date | None:
    if args.dps_tail_cutoff.lower() == "none":
        return None
    if args.dps_tail_cutoff.lower() != "auto":
        return parse_date_arg(args.dps_tail_cutoff)

    cutoffs = []
    for dps_path in dps_paths:
        try:
            cutoff = resolve_dps_tail_cutoff(
                dps_path,
                args.dps_tail_cutoff,
                sheet_keywords=sheet_keywords,
                part_number_headers=part_number_headers,
            )
        except (SystemExit, Exception) as exc:  # noqa: BLE001 - 壞檔稍後合併時會再略過
            warn(f"DPS 來源檔 {dps_path.name} 無法推斷末欄彙總桶，已略過此步。原因：{exc}")
            continue
        if cutoff is not None:
            cutoffs.append(cutoff)

    unique = sorted(set(cutoffs))
    if not unique:
        return None
    if len(unique) > 1:
        warn(
            "多份 DPS 來源檔推斷出不同末欄彙總桶，"
            f"將使用最早日期 {unique[0]}；候選：{', '.join(map(str, unique))}"
        )
    return unique[0]


def log_single_dps_info(info: dict, dps_out: Path, title: str) -> None:
    log(f"\n--- {title} ---")
    log(f"  來源            ：{info['source'].name}")
    log(f"  來源工作表      ：{info['source_sheet']}")
    log(f"  料號欄          ：{info['part_number_header']}")
    log(f"  表頭列          ：第 {info['header_row']} 列")
    log(f"  日期欄          ：{info['date_columns']} 欄 / {info['dates']} 個日期"
        f"（{info['date_range'][0]} ~ {info['date_range'][1]}，D+N 兩班合併）")
    if info["tail_cutoff"]:
        log(f"  末欄彙總桶      ：{info['tail_cutoff']} 起之日期併入同一欄"
            f"（沿用既有整理後版面）")
    else:
        log("  末欄彙總桶      ：未使用，每個日期各自成欄")
    log(f"  輸出            ：{info['rows']} 列 x {info['out_columns']} 個日期欄，"
        f"合計 {info['grand_total']:,} pcs")
    if info["excluded"]:
        total = clean_number(sum(info["excluded"].values()))
        log(f"  已排除 * 料號   ：{len(info['excluded'])} 個，合計 {total:,} pcs"
            f"（用 --include-star-parts 可保留）")
        for pn, qty in sorted(info["excluded"].items()):
            log(f"      - {pn}  {clean_number(qty):,}")
    if info["text_cells"]:
        log(f"  日期區文字格    ：{info['text_cells']} 格（已當 0 計）")
    log_dropped_zero_dps_rows(info.get("dropped_zero_rows", []))
    log_trimmed_trailing_zero_dates(info.get("trimmed_trailing_zero_dates", []))
    log("  輸出格式        ：料號文字；數據與 total 為數值")
    log(f"  產出檔          ：{dps_out}")


def log_merged_dps_info(info: dict, dps_out: Path, title: str) -> None:
    log(f"\n--- {title} ---")
    log(f"  模式            ：合併所有可用 DPS 檔")
    log(f"  成功併入        ：{len(info['sources'])} 份")
    for detail in info["source_details"]:
        log(
            f"      - {detail['source'].name}；sheet={detail['source_sheet']}；"
            f"料號欄={detail['part_number_header']}；"
            f"日期={detail['date_range'][0]} ~ {detail['date_range'][1]}"
        )
    if info["skipped"]:
        log(f"  已略過          ：{len(info['skipped'])} 份")
        for path, reason in info["skipped"]:
            log(f"      - {path.name}：{reason}")
    log(f"  日期欄          ：{info['date_columns']} 欄 / {info['dates']} 個日期"
        f"（{info['date_range'][0]} ~ {info['date_range'][1]}，同料號同日期累加）")
    if info["tail_cutoff"]:
        log(f"  末欄彙總桶      ：{info['tail_cutoff']} 起之日期併入同一欄")
    else:
        log("  末欄彙總桶      ：未使用，每個日期各自成欄")
    log(f"  輸出            ：{info['rows']} 列 x {info['out_columns']} 個日期欄，"
        f"合計 {info['grand_total']:,} pcs")
    if info["excluded"]:
        total = clean_number(sum(info["excluded"].values()))
        log(f"  已排除 * 料號   ：{len(info['excluded'])} 個，合計 {total:,} pcs"
            f"（用 --include-star-parts 可保留）")
    if info["text_cells"]:
        log(f"  日期區文字格    ：{info['text_cells']} 格（已當 0 計）")
    log_dropped_zero_dps_rows(info.get("dropped_zero_rows", []))
    log_trimmed_trailing_zero_dates(info.get("trimmed_trailing_zero_dates", []))
    log("  輸出格式        ：料號文字；數據與 total 為數值")
    log(f"  產出檔          ：{dps_out}")
