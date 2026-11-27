"""CTB source workbook discovery and row readers."""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Sequence

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from ..common import normalize_label, normalize_part_number, numeric
from .models import BomRow, DpsPpDemandRow, OpenPoRecord, Period, ShortageRecord


CTB_SHEET = "CTB"
CTB_BOM_SHEET = "BOM1"
CTB_OVER_SHORTAGE_SHEET = "over shortage"
CTB_OPEN_PO_SHEET = "open po"
CTB_DPS_PP_SHEET = "DPS+PP"


def _sheet_name(wb, target: str) -> str | None:
    target_norm = normalize_label(target)
    return next((name for name in wb.sheetnames if normalize_label(name) == target_norm), None)


def _parse_date(value) -> dt.date | None:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y%m%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _date_header_text(value) -> str:
    date = _parse_date(value)
    return date.isoformat() if date else ("" if value is None else str(value))


def _month_label(date: dt.date | None, fallback: str = "") -> str:
    return date.strftime("%b").upper() if date else fallback


def read_dps_pp_rows(dps_pp_path: Path) -> tuple[list[Period], list[DpsPpDemandRow]]:
    wb = load_workbook(dps_pp_path, data_only=True)
    try:
        sheet_name = _sheet_name(wb, CTB_DPS_PP_SHEET)
        if sheet_name is None:
            raise SystemExit(f"{dps_pp_path.name} 內找不到 {CTB_DPS_PP_SHEET} 工作表")
        ws = wb[sheet_name]
        total_col = None
        for cell in ws[4]:
            text = normalize_label(cell.value)
            if text == "total":
                total_col = cell.column
                break
        if total_col is None:
            raise SystemExit(f"{dps_pp_path.name} 的 DPS+PP 找不到 total 欄")

        periods: list[Period] = []
        for col in range(2, total_col):
            raw_date = ws.cell(4, col).value
            start = _parse_date(raw_date)
            row2 = "" if ws.cell(2, col).value is None else str(ws.cell(2, col).value)
            row3 = "" if ws.cell(3, col).value is None else str(ws.cell(3, col).value)
            row4 = _date_header_text(raw_date)
            label = row4 or row2 or get_column_letter(col)
            periods.append(
                Period(
                    label=label,
                    start=start,
                    header1="" if ws.cell(1, col).value is None else str(ws.cell(1, col).value),
                    header2=row2,
                    header3=row3,
                    header4=row4,
                    source_col=col,
                )
            )

        demand_rows: list[DpsPpDemandRow] = []
        for row_idx, row in enumerate(ws.iter_rows(min_row=5, values_only=True), start=5):
            parent = normalize_part_number(row[0])
            if not parent:
                continue
            values = [
                numeric(row[period.source_col - 1] if period.source_col - 1 < len(row) else None)
                for period in periods
            ]
            demand_rows.append(DpsPpDemandRow(row_idx, parent, values))
        return periods, demand_rows
    finally:
        wb.close()


def read_dps_pp(dps_pp_path: Path) -> tuple[list[Period], dict[str, list[float]]]:
    periods, demand_rows = read_dps_pp_rows(dps_pp_path)
    demand_by_parent: dict[str, list[float]] = {}
    for row in demand_rows:
        existing = demand_by_parent.setdefault(row.parent, [0.0] * len(periods))
        for idx, value in enumerate(row.demand):
            existing[idx] += value
    return periods, demand_by_parent


def _find_header_row(ws, labels: Sequence[str], max_row: int = 20) -> int | None:
    targets = {normalize_label(label) for label in labels}
    for row_idx in range(1, min(ws.max_row, max_row) + 1):
        values = {
            normalize_label(ws.cell(row_idx, col).value)
            for col in range(1, ws.max_column + 1)
            if ws.cell(row_idx, col).value is not None
        }
        if targets.issubset(values):
            return row_idx
    return None


def _header_cols(ws, row_idx: int) -> dict[str, int]:
    cols = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(row_idx, col).value
        if value is None:
            continue
        text = normalize_label(value)
        if text:
            cols.setdefault(text, col)
    return cols


def _find_col(headers: dict[str, int], aliases: Sequence[str]) -> int | None:
    normalized = [normalize_label(alias) for alias in aliases]
    for key, col in headers.items():
        if any(alias == key for alias in normalized):
            return col
    for key, col in headers.items():
        if any(alias in key for alias in normalized):
            return col
    return None


def _find_col_from_aliases(headers: dict[str, int], aliases: Sequence[str]) -> int | None:
    normalized_aliases = [normalize_label(alias) for alias in aliases]
    for alias in normalized_aliases:
        if alias in headers:
            return headers[alias]
    for alias in normalized_aliases:
        for key, column in headers.items():
            if alias in key:
                return column
    return None


def _find_header_row_with_aliases(ws, alias_groups: Sequence[Sequence[str]], max_row: int = 20) -> int | None:
    for row_idx in range(1, min(ws.max_row, max_row) + 1):
        headers = _header_cols(ws, row_idx)
        if all(_find_col_from_aliases(headers, aliases) is not None for aliases in alias_groups):
            return row_idx
    return None


def _find_over_shortage_col(headers: dict[str, int]) -> int | None:
    return _find_col(headers, ["OVER SHORTAGE", "Over Shortage", "OVER_SHORTAGE"])


def read_bom_rows(
    bom_path: Path,
    periods: Sequence[Period],
    demand_by_parent: dict[str, list[float]],
) -> list[BomRow]:
    wb = load_workbook(bom_path, data_only=True)
    try:
        sheet_name = _sheet_name(wb, CTB_BOM_SHEET)
        if sheet_name is None:
            raise SystemExit(f"{bom_path.name} 內找不到 {CTB_BOM_SHEET} 工作表")
        ws = wb[sheet_name]
        header_row = _find_header_row(ws, ["Child P/N", "USE"], max_row=10)
        if header_row is None:
            raise SystemExit(f"{bom_path.name} 的 BOM1 找不到 Child P/N / USE 表頭")
        headers = _header_cols(ws, header_row)
        child_col = _find_col(headers, ["Child P/N", "Child PN", "Child"])
        use_col = _find_col(headers, ["USE"])
        vendor_col = _find_col(headers, ["vendor", "vender"])
        remark_col = _find_col(headers, ["Remark"])
        model_col = _find_col(headers, ["Model"])
        if child_col is None or use_col is None:
            raise SystemExit(f"{bom_path.name} 的 BOM1 缺少 Child P/N 或 USE 欄")
        parent_col = child_col - 1 if child_col > 1 else None

        rows = []
        for row_idx in range(header_row + 1, ws.max_row + 1):
            child = ws.cell(row_idx, child_col).value
            parent = ws.cell(row_idx, parent_col).value if parent_col else None
            if child is None or parent is None:
                continue
            child_text = normalize_part_number(child)
            parent_text = normalize_part_number(parent)
            if not child_text or not parent_text:
                continue
            use = numeric(ws.cell(row_idx, use_col).value)
            if use == 0:
                continue
            parent_demand = demand_by_parent.get(parent_text, [0.0] * len(periods))
            vendor_value = "" if vendor_col is None else ws.cell(row_idx, vendor_col).value
            vendor_text = "" if vendor_value is None else str(vendor_value).strip()
            rows.append(
                BomRow(
                    source_row=row_idx,
                    category="" if model_col is None or ws.cell(row_idx, model_col).value is None else str(ws.cell(row_idx, model_col).value).strip(),
                    parent=parent_text,
                    child=child_text,
                    use=use,
                    remark="" if remark_col is None or ws.cell(row_idx, remark_col).value is None else str(ws.cell(row_idx, remark_col).value).strip(),
                    vendor=vendor_text,
                    demand=[value * use for value in parent_demand],
                )
            )
        return rows
    finally:
        wb.close()


def _merge_shortage_record(existing: ShortageRecord, incoming: ShortageRecord) -> None:
    if not existing.description:
        existing.description = incoming.description
    if not existing.buyer:
        existing.buyer = incoming.buyer
    if not existing.planner:
        existing.planner = incoming.planner
    if not existing.lead_time:
        existing.lead_time = incoming.lead_time
    existing.po_remain += incoming.po_remain
    existing.over_shortage += incoming.over_shortage
    existing.hld += incoming.hld
    existing.bor_mm += incoming.bor_mm
    existing.overshortage1 += incoming.overshortage1


def read_over_shortage(over_shortage_path: Path) -> dict[str, ShortageRecord]:
    wb = load_workbook(over_shortage_path, data_only=True)
    try:
        sheet_name = _sheet_name(wb, CTB_OVER_SHORTAGE_SHEET)
        if sheet_name is None:
            raise SystemExit(f"{over_shortage_path.name} 內找不到 {CTB_OVER_SHORTAGE_SHEET} 工作表")
        ws = wb[sheet_name]
        header_row = _find_header_row(ws, ["Part No"], max_row=10)
        if header_row is None:
            raise SystemExit(f"{over_shortage_path.name} 的 {CTB_OVER_SHORTAGE_SHEET} 找不到 Part No 表頭")
        headers = _header_cols(ws, header_row)
        part_col = _find_col(headers, ["Part No"])
        if part_col is None:
            raise SystemExit(f"{over_shortage_path.name} 的 {CTB_OVER_SHORTAGE_SHEET} 缺少 Part No 欄")

        description_col = _find_col(headers, ["Description", "DESCRIPTION"])
        planner_col = _find_col(headers, ["Planner", "PLANNER"])
        buyer_col = _find_col(headers, ["Buyer"])
        lead_time_col = _find_col(headers, ["LT", "Lead Time"])
        po_remain_col = _find_col(headers, ["PO_REMAIN", "Po Remain"])
        over_col = _find_over_shortage_col(headers)
        if over_col is None:
            raise SystemExit(f"{over_shortage_path.name} 的 {CTB_OVER_SHORTAGE_SHEET} 缺少 OVER SHORTAGE 欄")
        hld_col = _find_col(headers, ["HLD"])
        bor_col = _find_col(headers, ["BOR MM"])
        overshortage1_col = _find_col(headers, ["Overshortage1", "overshortage"])

        records = {}
        for row_idx in range(header_row + 1, ws.max_row + 1):
            part_text = normalize_part_number(ws.cell(row_idx, part_col).value)
            if not part_text:
                continue
            record = ShortageRecord(
                part=part_text,
                description="" if description_col is None or ws.cell(row_idx, description_col).value is None else str(ws.cell(row_idx, description_col).value).strip(),
                buyer="" if buyer_col is None or ws.cell(row_idx, buyer_col).value is None else str(ws.cell(row_idx, buyer_col).value).strip(),
                planner="" if planner_col is None or ws.cell(row_idx, planner_col).value is None else str(ws.cell(row_idx, planner_col).value).strip(),
                lead_time="" if lead_time_col is None or ws.cell(row_idx, lead_time_col).value is None else str(ws.cell(row_idx, lead_time_col).value).strip(),
                po_remain=numeric(ws.cell(row_idx, po_remain_col).value if po_remain_col else None),
                over_shortage=numeric(ws.cell(row_idx, over_col).value),
                hld=numeric(ws.cell(row_idx, hld_col).value if hld_col else None),
                bor_mm=numeric(ws.cell(row_idx, bor_col).value if bor_col else None),
                overshortage1=numeric(ws.cell(row_idx, overshortage1_col).value if overshortage1_col else None),
            )
            existing = records.get(part_text)
            if existing is None:
                records[part_text] = record
            else:
                _merge_shortage_record(existing, record)
        return records
    finally:
        wb.close()


def read_open_po(open_po_path: Path) -> list[OpenPoRecord]:
    wb = load_workbook(open_po_path, data_only=True)
    try:
        sheet_name = _sheet_name(wb, CTB_OPEN_PO_SHEET)
        if sheet_name is None:
            raise SystemExit(f"{open_po_path.name} 內找不到 {CTB_OPEN_PO_SHEET} 工作表")
        ws = wb[sheet_name]
        header_row = _find_header_row_with_aliases(
            ws,
            (("Item", "Part No.", "Part No"), ("Quantity Due", "Qty UnRCV")),
            max_row=10,
        )
        if header_row is None:
            raise SystemExit(f"{open_po_path.name} 的 open po 找不到 Item / Part No. 與 Quantity Due / Qty UnRCV 表頭")
        headers = _header_cols(ws, header_row)
        key_col = _find_col(headers, ["料号+厂商", "料號+廠商", "part supplier key"])
        item_col = _find_col_from_aliases(headers, ["Item", "Part No.", "Part No"])
        quantity_col = _find_col_from_aliases(headers, ["Quantity Due", "Qty UnRCV"])
        supplier_col = _find_col_from_aliases(headers, ["Supplier", "Shipping Site Code"])
        supplier_site_col = _find_col_from_aliases(headers, ["Supplier Site", "Trading Vendor"])
        need_by_col = _find_col(headers, ["Need By Date"])
        if item_col is None or quantity_col is None:
            raise SystemExit(f"{open_po_path.name} 的 open po 缺少 Item / Part No. 或 Quantity Due / Qty UnRCV 欄")

        records = []
        for row_idx in range(header_row + 1, ws.max_row + 1):
            item_text = normalize_part_number(ws.cell(row_idx, item_col).value)
            if not item_text:
                continue
            quantity_due = numeric(ws.cell(row_idx, quantity_col).value)
            if quantity_due == 0:
                continue
            supplier_site = "" if supplier_site_col is None or ws.cell(row_idx, supplier_site_col).value is None else str(ws.cell(row_idx, supplier_site_col).value).strip()
            key = normalize_part_number(ws.cell(row_idx, key_col).value) if key_col and ws.cell(row_idx, key_col).value is not None else ""
            if not key:
                key = f"{item_text}{supplier_site}"
            records.append(
                OpenPoRecord(
                    source_row=row_idx,
                    key=key,
                    item=item_text,
                    supplier="" if supplier_col is None or ws.cell(row_idx, supplier_col).value is None else str(ws.cell(row_idx, supplier_col).value).strip(),
                    supplier_site=supplier_site,
                    quantity_due=quantity_due,
                    need_by_date=_parse_date(ws.cell(row_idx, need_by_col).value if need_by_col else None),
                )
            )
        return records
    finally:
        wb.close()


__all__ = [
    "read_bom_rows",
    "read_dps_pp",
    "read_dps_pp_rows",
    "read_open_po",
    "read_over_shortage",
]
