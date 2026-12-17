"""Direct RAKEN CTB input and scheduling.

RAKEN CTB files are already arranged as Demand / ETA / Balance blocks.  They
do not use the AVTC CTB columns, nor do they need the DPS+PP/reference/shortage
workbooks.  This module keeps that input contract separate from the legacy
RAKEN adapter used by the DPS+PP workflow.
"""

from __future__ import annotations

import ast
import datetime as dt
import re
from collections import defaultdict
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_CEILING, ROUND_FLOOR, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Callable, Mapping, Sequence

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string

from .common import EXCEL_EPOCH, clean_number, normalize_label, normalize_part_number
from .ctb_models import Period
from .eta import EtaReportRow, write_eta_report


RAKEN_CTB_SHEET = "CTB"
RAKEN_CTB_OUTPUT_NAME = "CTB.xlsx"
RAKEN_CTB_ETA_OUTPUT_NAME = "ETA.xlsx"
_VENDOR_CODE_RE = re.compile(r"^(?=.*[A-Za-z])(?=.*\d)[A-Za-z0-9]+$")
_QUANTITY_NUMBER_FORMAT = "#,##0.##;[Red]-#,##0.##;0"
_MISSING_MOQ_MESSAGE = "缺少MOQ資訊，不進行排程"


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _key(value: Any) -> str:
    return normalize_part_number(value).strip().casefold()


def _number(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = _text(value).replace(",", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _round_quantity(value: Any) -> int:
    """Round a CTB quantity to a whole unit, with halves away from zero."""
    number = _number(value)
    if number is None:
        return 0
    try:
        return int(Decimal(str(number)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    except (ArithmeticError, ValueError):
        return 0


def normalize_vendor_code(value: Any) -> str:
    """Return a valid mixed alphanumeric Vendor Code, or ``""``.

    Pure numeric values such as ``349`` are material/vendor sequence numbers,
    not the selectable RAKEN vendor key.
    """
    text = _text(value)
    if not text or not _VENDOR_CODE_RE.fullmatch(text):
        return ""
    return text.upper()


def _excel_date(value: Any) -> dt.date | None:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    number = _number(value)
    if number is None or not 30000 <= number <= 60000:
        return None
    return EXCEL_EPOCH + dt.timedelta(days=int(number))


def _header_key(value: Any) -> str:
    return normalize_label(_text(value)).replace(" ", "").replace("_", "")


def _find_header_column(headers: Sequence[Any], aliases: Sequence[str]) -> int | None:
    normalized = {_header_key(alias) for alias in aliases}
    for index, value in enumerate(headers, start=1):
        if _header_key(value) in normalized:
            return index
    for index, value in enumerate(headers, start=1):
        key = _header_key(value)
        if key and any(alias in key for alias in normalized):
            return index
    return None


def _row_type(value: Any) -> str:
    text = _text(value).casefold()
    if text.startswith("avtc demand") or text.startswith("demand"):
        return "demand"
    if text.startswith("eta"):
        return "eta"
    if text.startswith("balance"):
        return "balance"
    return ""


@dataclass(frozen=True)
class RakenCtbLayout:
    sheet_name: str
    header_row: int
    date_row: int
    part_col: int
    vendor_col: int
    opo_col: int
    row_type_col: int
    period_columns: tuple[int, ...]
    moq_col: int | None = None


@dataclass
class _RakenRow:
    row: int
    row_type: str
    part: str
    vendor_code: str
    vendor: str
    opo: float | None
    values: list[float]
    row_label: str = ""
    moq: float | None = None


@dataclass
class _RakenGroup:
    balance: _RakenRow
    demand_rows: list[_RakenRow] = field(default_factory=list)
    eta_rows: list[_RakenRow] = field(default_factory=list)


def _find_layout(ws) -> RakenCtbLayout | None:
    header_row = None
    part_col = vendor_col = opo_col = row_type_col = moq_col = None
    header_values = list(
        ws.iter_rows(min_row=1, max_row=min(ws.max_row, 12), values_only=True)
    )
    for row_number, row_values in enumerate(header_values, start=1):
        headers = list(row_values)
        candidate_part = _find_header_column(headers, ("Part No", "Item", "ITEM", "料号"))
        candidate_vendor = _find_header_column(headers, ("Vendor Code", "Vender Code"))
        candidate_opo = _find_header_column(headers, ("OPO", "Open PO"))
        candidate_moq = _find_header_column(headers, ("MOQ", "Minimum Order Quantity"))
        candidate_type = _find_header_column(headers, ("Row Type", "进料时间", "demand"))
        if candidate_part and candidate_vendor and candidate_opo and candidate_type:
            header_row = row_number
            part_col, vendor_col, opo_col, row_type_col, moq_col = (
                candidate_part,
                candidate_vendor,
                candidate_opo,
                candidate_type,
                candidate_moq,
            )
            break
    if header_row is None:
        return None

    date_row = None
    best_dates: list[int] = []
    for row_number, row_values in enumerate(header_values, start=1):
        date_columns = [
            col
            for col, value in enumerate(row_values, start=1)
            if _excel_date(value) is not None
        ]
        if len(date_columns) > len(best_dates):
            date_row, best_dates = row_number, date_columns
    if date_row is None or len(best_dates) < 3:
        return None
    # Keep the actual columns instead of assuming they are contiguous.  The
    # Merry workbook intentionally has a blank P column before its periods.
    return RakenCtbLayout(
        sheet_name=ws.title,
        header_row=header_row,
        date_row=date_row,
        part_col=part_col,
        vendor_col=vendor_col,
        opo_col=opo_col,
        row_type_col=row_type_col,
        period_columns=tuple(best_dates),
        moq_col=moq_col,
    )


def read_raken_ctb_layout(path: Path) -> RakenCtbLayout:
    wb = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        sheet_name = next(
            (
                name
                for name in wb.sheetnames
                if normalize_label(name) == normalize_label(RAKEN_CTB_SHEET)
                or normalize_label(RAKEN_CTB_SHEET) in normalize_label(name)
            ),
            None,
        )
        if sheet_name is None:
            raise ValueError(f"{path.name} 內找不到 {RAKEN_CTB_SHEET} 工作表")
        layout = _find_layout(wb[sheet_name])
        if layout is None:
            raise ValueError(
                f"{path.name} 的 CTB 無法辨識 Part No、Vendor Code、OPO、列類型與日期期間"
            )
        if layout.moq_col is None:
            raise ValueError(f"{path.name} 的 CTB 缺少 MOQ 欄位，無法開始排程")
        return layout
    finally:
        wb.close()


def find_raken_ctb_workbook(input_dir: Path) -> Path:
    candidates = []
    missing_moq_errors: list[str] = []
    for path in input_dir.glob("*.xlsx"):
        if path.name.startswith("~$"):
            continue
        try:
            read_raken_ctb_layout(path)
        except Exception as exc:
            if "缺少 MOQ 欄位" in str(exc):
                missing_moq_errors.append(str(exc))
            continue
        candidates.append(path)
    if not candidates:
        if missing_moq_errors:
            raise ValueError("；".join(missing_moq_errors))
        raise ValueError(
            f"找不到 RAKEN CTB 原檔：{input_dir} 內需有包含 CTB、Vendor Code、OPO、MOQ 與日期期間的 .xlsx"
        )
    return max(candidates, key=lambda path: path.stat().st_mtime)


def has_raken_ctb_input_candidates(input_dir: Path) -> bool:
    if not input_dir.is_dir():
        return False
    try:
        find_raken_ctb_workbook(input_dir)
    except Exception:
        return False
    return True


def read_raken_ctb_vendor_codes(path: Path) -> tuple[tuple[str, str], ...]:
    """Return one selectable Vendor Code per code from eligible ETA rows."""
    layout = read_raken_ctb_layout(path)
    wb = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        ws = wb[layout.sheet_name]
        result: dict[str, tuple[str, str]] = {}
        supplier_col = _find_supplier_column(ws, layout)
        max_col = max(
            layout.row_type_col,
            layout.vendor_col,
            layout.opo_col,
            layout.moq_col or 0,
            supplier_col or 0,
        )
        for values in ws.iter_rows(
            min_row=layout.header_row + 1,
            max_row=ws.max_row,
            max_col=max_col,
            values_only=True,
        ):
            if _row_type(values[layout.row_type_col - 1]) != "eta":
                continue
            code = normalize_vendor_code(values[layout.vendor_col - 1])
            opo = _number(values[layout.opo_col - 1])
            moq = _number(values[layout.moq_col - 1]) if layout.moq_col else None
            if not code or opo is None or opo <= 0 or moq is None or moq <= 0:
                continue
            supplier = _text(values[supplier_col - 1]) if supplier_col else ""
            result.setdefault(code.casefold(), (code, supplier))
        return tuple(result.values())
    finally:
        wb.close()


def _find_supplier_column(ws, layout: RakenCtbLayout) -> int | None:
    headers = list(
        next(
            ws.iter_rows(
                min_row=layout.header_row,
                max_row=layout.header_row,
                values_only=True,
            ),
            (),
        )
    )
    supplier_aliases = {
        _header_key(alias)
        for alias in ("Vendor", "vendor簡称", "vendor简称", "供應商", "供应商")
    }
    for index, value in enumerate(headers, start=1):
        key = _header_key(value)
        if key in supplier_aliases and "code" not in key:
            return index
    return None


def _periods(ws, layout: RakenCtbLayout) -> list[Period]:
    periods: list[Period] = []
    date_values = list(
        next(
            ws.iter_rows(
                min_row=layout.date_row,
                max_row=layout.date_row,
                max_col=max(layout.period_columns),
                values_only=True,
            ),
            (),
        )
    )
    header_rows: dict[int, list[Any]] = {}
    for header_row in range(max(layout.date_row - 3, 1), layout.date_row):
        header_rows[header_row] = list(
            next(
                ws.iter_rows(
                    min_row=header_row,
                    max_row=header_row,
                    max_col=max(layout.period_columns),
                    values_only=True,
                ),
                (),
            )
        )
    for col in layout.period_columns:
        value = date_values[col - 1] if col <= len(date_values) else None
        start = _excel_date(value)
        if start is None:
            continue
        header_values = [
            _text(header_rows.get(max(layout.date_row - offset, 1), [None])[col - 1])
            if col <= len(header_rows.get(max(layout.date_row - offset, 1), ()))
            else ""
            for offset in (3, 2, 1)
        ]
        periods.append(
            Period(
                label=start.isoformat(),
                start=start,
                header1=header_values[0],
                header2=header_values[1],
                header3=header_values[2],
                header4=start.isoformat(),
                source_col=col,
            )
        )
    return periods


def _read_rows(ws, layout: RakenCtbLayout, periods: Sequence[Period]) -> list[_RakenRow]:
    rows: list[_RakenRow] = []
    period_columns = [period.source_col for period in periods]
    supplier_col = _find_supplier_column(ws, layout)
    max_col = max(
        period_columns
        + [layout.part_col, layout.vendor_col, layout.opo_col, layout.row_type_col]
        + ([layout.moq_col] if layout.moq_col else [])
    )
    for row_number, row_values in enumerate(
        ws.iter_rows(
            min_row=layout.header_row + 1,
            max_row=ws.max_row,
            max_col=max_col,
            values_only=True,
        ),
        start=layout.header_row + 1,
    ):
        raw_row_type = row_values[layout.row_type_col - 1] if layout.row_type_col <= len(row_values) else None
        row_type = _row_type(raw_row_type)
        if not row_type:
            continue
        values = []
        for col in period_columns:
            raw_value = row_values[col - 1] if col <= len(row_values) else None
            number = _number(raw_value)
            if row_type == "demand":
                values.append(_round_quantity(number))
            else:
                values.append(number or 0.0)
        rows.append(
            _RakenRow(
                row=row_number,
                row_type=row_type,
                part=(
                    _text(row_values[layout.part_col - 1] if layout.part_col <= len(row_values) else None)
                    or (_text(raw_row_type) if row_type == "balance" else "")
                ),
                vendor_code=normalize_vendor_code(row_values[layout.vendor_col - 1] if layout.vendor_col <= len(row_values) else None),
                vendor=_text(row_values[supplier_col - 1]) if supplier_col and supplier_col <= len(row_values) else "",
                opo=_number(row_values[layout.opo_col - 1] if layout.opo_col <= len(row_values) else None),
                values=values,
                row_label=_text(raw_row_type),
                moq=(
                    _number(row_values[layout.moq_col - 1])
                    if layout.moq_col and layout.moq_col <= len(row_values)
                    else None
                ),
            )
        )
    return rows


def _balance_matches(balance_part: str, candidate_part: str) -> bool:
    balance_text = _text(balance_part)
    fragment = re.search(r"[（(]([^）)]+)[）)]", balance_text)
    balance_key = _key(fragment.group(1) if fragment else balance_text)
    candidate_key = _key(candidate_part)
    if not balance_key or not candidate_key:
        return False
    if balance_key == candidate_key:
        return True
    # MLCC uses labels such as Balance（01155） while the detail rows contain
    # the complete part number 0115510511D7.
    return balance_key in candidate_key or candidate_key in balance_key


def _groups(rows: Sequence[_RakenRow]) -> list[_RakenGroup]:
    result: list[_RakenGroup] = []
    segment: list[_RakenRow] = []
    assigned_parts: set[str] = set()
    for item in rows:
        if item.row_type == "balance":
            label_key = _key(item.part)
            if "ttl" in label_key or "ttl" in _key(item.row_label):
                # Balance TTL is a summary row.  It terminates the current
                # block but must never be scheduled as a separate part.
                assigned_parts = set()
                segment = []
                continue
            if not item.part and not segment:
                continue  # Empty summary rows are not targets.
            matching = [
                row for row in segment
                if _balance_matches(item.part, row.part)
            ]
            if not matching:
                # Some RAKEN Balance labels contain a supplier name or another
                # note instead of a Part No.  If the label cannot identify a
                # part, use the next unassigned Demand/ETA part in source order.
                part_keys = []
                for row in segment:
                    row_key = _key(row.part)
                    if row_key and row_key not in part_keys:
                        part_keys.append(row_key)
                fallback_key = next(
                    (row_key for row_key in part_keys if row_key not in assigned_parts),
                    None,
                )
                if fallback_key:
                    matching = [row for row in segment if _key(row.part) == fallback_key]
            if matching:
                result.append(
                    _RakenGroup(
                        balance=item,
                        demand_rows=[row for row in matching if row.row_type == "demand"],
                        eta_rows=[row for row in matching if row.row_type == "eta"],
                    )
                )
                assigned_parts.update(_key(row.part) for row in matching if _key(row.part))
            else:
                assigned_parts = set()
                segment = []
            continue
        segment.append(item)
    return result


def _vendor_allocation(total: float, rows: Sequence[_RakenRow]) -> dict[str, float]:
    opo_by_vendor: dict[str, float] = defaultdict(float)
    for row in rows:
        if row.vendor_code and row.opo is not None and row.opo > 0:
            opo_by_vendor[row.vendor_code.casefold()] += row.opo
    total_opo = sum(opo_by_vendor.values())
    if total <= 0 or total_opo <= 0:
        return {}
    allocations = {
        code: total * opo / total_opo
        for code, opo in opo_by_vendor.items()
    }
    return allocations


def _round_allocations(values: Mapping[Any, float], total: float) -> dict[Any, int]:
    """Apportion an integer total by weight using largest remainders."""
    target = _round_quantity(total)
    positive_values = {
        key: Decimal(str(value))
        for key, value in values.items()
        if value > 0
    }
    if target <= 0 or not positive_values:
        return {}
    total_weight = sum(positive_values.values())
    raw_units = {
        key: Decimal(target) * weight / total_weight
        for key, weight in positive_values.items()
    }
    rounded_units = {
        key: int(value.to_integral_value(rounding=ROUND_FLOOR))
        for key, value in raw_units.items()
    }
    remainder = target - sum(rounded_units.values())
    ranked = sorted(
        positive_values,
        key=lambda key: (
            -(raw_units[key] - rounded_units[key]),
            str(key).casefold(),
            str(key),
        ),
    )
    for key in ranked[:remainder]:
        rounded_units[key] += 1
    return rounded_units


def _period_index(periods: Sequence[Period], target: dt.date | None) -> int | None:
    dated = [(idx, period.start) for idx, period in enumerate(periods) if period.start]
    if not dated:
        return None
    if target is None:
        return dated[-1][0]
    for idx, start in dated:
        if start >= target:
            return idx
    return dated[-1][0]


def _round_up_to_multiple(value: float, multiple: float) -> int:
    """Round a positive quantity up to the next multiple of its MOQ."""
    quantity = _number(value)
    step = _number(multiple)
    if quantity is None or step is None or quantity <= 0 or step <= 0:
        return 0
    decimal_quantity = Decimal(str(quantity))
    decimal_step = Decimal(str(step))
    rounded = (
        (decimal_quantity / decimal_step).to_integral_value(rounding=ROUND_CEILING)
        * decimal_step
    )
    return int(rounded.to_integral_value(rounding=ROUND_CEILING))


def _schedule_group(
    group: _RakenGroup,
    periods: Sequence[Period],
    lead_days: Mapping[str, int],
    *,
    balance_baseline: Sequence[float] | None = None,
) -> tuple[dict[int, list[float]], list[str]]:
    eligible = [
        row for row in group.eta_rows
        if row.vendor_code
        and row.opo is not None
        and row.opo > 0
        and row.moq is not None
        and row.moq > 0
    ]
    schedules: dict[int, list[float]] = {
        row.row: [0.0] * len(periods) for row in group.eta_rows
    }
    warnings: list[str] = []
    if not eligible:
        if any(value < 0 for value in group.balance.values):
            warnings.append(
                f"{group.balance.row} 列有負 Balance，但沒有 OPO > 0 的有效 ETA Vendor Code，未新增 ETA"
            )
        return schedules, warnings
    baseline = list(balance_baseline if balance_baseline is not None else group.balance.values)
    generated = [0.0] * len(periods)
    row_opo = {
        row.row: row.opo for row in eligible
        if row.opo is not None and row.opo > 0
    }
    group_moq = max(
        int(Decimal(str(row.moq)).to_integral_value(rounding=ROUND_CEILING))
        for row in eligible
        if row.moq is not None
    )
    for period_index in range(len(periods)):
        effective_balance = baseline[period_index] + sum(generated[: period_index + 1])
        if effective_balance >= 0:
            continue
        shortage = -effective_balance
        rounded_shortage = _round_up_to_multiple(shortage, group_moq)
        moq_lots = rounded_shortage // group_moq if group_moq else 0
        vendor_lot_allocations = _round_allocations(
            _vendor_allocation(moq_lots, eligible), moq_lots
        )
        if not vendor_lot_allocations:
            warnings.append(f"{group.balance.row} 列沒有 OPO > 0 的有效 Vendor Code，無法分配不足量")
            break
        for vendor_key, lot_count in vendor_lot_allocations.items():
            if lot_count <= 0:
                continue
            vendor_rows = [row for row in eligible if row.vendor_code.casefold() == vendor_key]
            days = int(lead_days.get(vendor_key, 15))
            target_date = periods[period_index].start
            if target_date is not None:
                target_date -= dt.timedelta(days=max(days, 0))
            target_index = _period_index(periods, target_date)
            if target_index is None:
                continue
            if target_index > period_index:
                warnings.append(
                    f"{group.balance.row} 列 Vendor Code {vendor_rows[0].vendor_code} "
                    "提前天數無法補足目前期間，已排入最早可用期間"
                )
            row_lot_allocations = _round_allocations(
                {row.row: row_opo[row.row] or 0 for row in vendor_rows},
                lot_count,
            )
            for row_number, row_lots in row_lot_allocations.items():
                row_quantity = row_lots * group_moq
                schedules[row_number][target_index] += row_quantity
                generated[target_index] += row_quantity
    return schedules, warnings


def _apply_quantity_formats(ws, layout: RakenCtbLayout, last_row: int) -> None:
    quantity_columns = list(layout.period_columns)
    quantity_columns.append(layout.opo_col)
    if layout.moq_col:
        quantity_columns.append(layout.moq_col)
    for row_number in range(layout.header_row + 1, last_row + 1):
        for col in quantity_columns:
            cell = ws.cell(row_number, col)
            cell.number_format = _QUANTITY_NUMBER_FORMAT
            if (
                isinstance(cell.value, (int, float))
                and not isinstance(cell.value, bool)
                and cell.value < 0
            ):
                cell.font = Font(color="FFFF0000")


def _write_period_values(
    ws,
    row: int,
    columns: Sequence[int],
    values: Sequence[float],
    *,
    blank_zeros: bool = False,
) -> None:
    for col, value in zip(columns, values):
        ws.cell(row, col).value = None if blank_zeros and not value else clean_number(value)


_CELL_REFERENCE_RE = re.compile(
    r"(?<![A-Za-z0-9_])\$?([A-Z]{1,3})\$?(\d+)(?![A-Za-z0-9_])",
    flags=re.IGNORECASE,
)
_SUM_RANGE_RE = re.compile(
    r"\bSUM\(\s*([^()]*)\s*\)",
    flags=re.IGNORECASE,
)
_A1_REFERENCE_RE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)$", flags=re.IGNORECASE)


def _a1_coordinates(reference: str) -> tuple[int, int]:
    match = _A1_REFERENCE_RE.fullmatch(reference.strip())
    if match is None:
        raise ValueError(f"不支援的 CTB 公式儲存格參照：{reference}")
    return int(match.group(2)), column_index_from_string(match.group(1).upper())


def _evaluate_arithmetic_node(node: ast.AST) -> float:
    if isinstance(node, ast.Expression):
        return _evaluate_arithmetic_node(node.body)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return float(node.value)
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, ast.UAdd):
        return _evaluate_arithmetic_node(node.operand)
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, ast.USub):
        return -_evaluate_arithmetic_node(node.operand)
    if isinstance(node, ast.BinOp):
        left = _evaluate_arithmetic_node(node.left)
        right = _evaluate_arithmetic_node(node.right)
        if isinstance(node.op, ast.Add):
            return left + right
        if isinstance(node.op, ast.Sub):
            return left - right
        if isinstance(node.op, ast.Mult):
            return left * right
        if isinstance(node.op, ast.Div):
            return left / right
    raise ValueError("不支援的 CTB Balance 公式運算")


def _evaluate_raken_formula(
    formula: str,
    cell_value: Callable[[int, int], float],
) -> float:
    """Evaluate the local arithmetic/SUM formulas used by RAKEN Balance rows."""
    expression = formula.strip()
    if expression.startswith("="):
        expression = expression[1:]

    def replace_sum(match: re.Match[str]) -> str:
        total = 0.0
        for argument in match.group(1).split(","):
            references = argument.strip().split(":", maxsplit=1)
            start_row, start_col = _a1_coordinates(references[0])
            end_row, end_col = _a1_coordinates(references[-1])
            total += sum(
                cell_value(row, col)
                for row in range(min(start_row, end_row), max(start_row, end_row) + 1)
                for col in range(min(start_col, end_col), max(start_col, end_col) + 1)
            )
        return repr(total)

    while True:
        expression, replacements = _SUM_RANGE_RE.subn(replace_sum, expression, count=1)
        if not replacements:
            break
    if re.search(r"\bSUM\s*\(", expression, flags=re.IGNORECASE):
        raise ValueError("不支援的 CTB SUM 公式格式")

    expression = _CELL_REFERENCE_RE.sub(
        lambda match: repr(
            cell_value(
                int(match.group(2)),
                column_index_from_string(match.group(1).upper()),
            )
        ),
        expression,
    )
    try:
        syntax = ast.parse(expression, mode="eval")
    except SyntaxError as exc:
        raise ValueError("不支援的 CTB Balance 公式格式") from exc
    return _evaluate_arithmetic_node(syntax)


def _is_ttl_balance(row: _RakenRow) -> bool:
    return "ttl" in _key(row.row_label) or "ttl" in _key(row.part)


def _sum_rows_expression(row_numbers: Sequence[int], col: int) -> str:
    references = [f"{get_column_letter(col)}{row}" for row in row_numbers]
    if not references:
        return "0"
    if len(references) == 1:
        return references[0]
    return f"SUM({','.join(references)})"


def _read_balance_formulas(
    formula_ws,
    rows: Sequence[_RakenRow],
    groups: Sequence[_RakenGroup],
    period_columns: Sequence[int],
    copy_last_col: int,
) -> dict[tuple[int, int], str]:
    balance_row_numbers = {row.row for row in rows if row.row_type == "balance"}
    formulas: dict[tuple[int, int], str] = {}
    if balance_row_numbers:
        for row_number, formula_row in enumerate(
            formula_ws.iter_rows(
                min_row=1,
                max_row=max(balance_row_numbers),
                max_col=copy_last_col,
                values_only=True,
            ),
            start=1,
        ):
            if row_number not in balance_row_numbers:
                continue
            for col, value in enumerate(formula_row, start=1):
                if isinstance(value, str) and value.startswith("="):
                    formulas[(row_number, col)] = value

    group_by_balance = {group.balance.row: group for group in groups}
    for row in rows:
        if row.row_type != "balance" or _is_ttl_balance(row):
            continue
        group = group_by_balance.get(row.row)
        for index, col in enumerate(period_columns):
            if (row.row, col) in formulas:
                continue
            eta_rows = [item.row for item in group.eta_rows] if group else []
            if index == 0:
                old_eta = sum(
                    item.values[index]
                    for item in group.eta_rows
                ) if group else 0.0
                initial_balance = row.values[index] - old_eta
                formula = f"={clean_number(initial_balance)}+{_sum_rows_expression(eta_rows, col)}"
            else:
                demand_rows = [item.row for item in group.demand_rows] if group else []
                previous = f"{get_column_letter(period_columns[index - 1])}{row.row}"
                formula = (
                    f"={previous}+{_sum_rows_expression(eta_rows, col)}"
                    f"-{_sum_rows_expression(demand_rows, col)}"
                )
            formulas[(row.row, col)] = formula

    # Balance TTL formulas are preserved when available.  For templates that
    # contain a static total row, use the associated material Balance rows so
    # edits to ETA quantities still flow through to the summary.
    section_balances: list[int] = []
    for row in rows:
        if row.row_type != "balance":
            continue
        if _is_ttl_balance(row):
            for col in period_columns:
                if (row.row, col) not in formulas:
                    formulas[(row.row, col)] = (
                        f"={_sum_rows_expression(section_balances, col)}"
                    )
            section_balances = []
        elif row.row in group_by_balance:
            section_balances.append(row.row)
    return formulas


def _formula_balance_baseline(
    group: _RakenGroup,
    rows: Sequence[_RakenRow],
    period_columns: Sequence[int],
    formulas: Mapping[tuple[int, int], str],
    values_by_cell: Mapping[tuple[int, int], Any],
) -> tuple[list[float], bool]:
    eta_rows = {row.row for row in rows if row.row_type == "eta"}
    period_column_set = set(period_columns)
    row_by_number = {row.row: row for row in rows}
    cache: dict[tuple[int, int], float] = {}
    evaluating: set[tuple[int, int]] = set()

    def cell_value(row_number: int, col_number: int) -> float:
        key = (row_number, col_number)
        if col_number in period_column_set and row_number in eta_rows:
            return 0.0
        if key in cache:
            return cache[key]
        formula = formulas.get(key)
        if formula is not None:
            if key in evaluating:
                raise ValueError("CTB Balance 公式參照形成循環")
            evaluating.add(key)
            try:
                value = _evaluate_raken_formula(formula, cell_value)
            finally:
                evaluating.remove(key)
            cache[key] = value
            return value
        raw_value = values_by_cell.get(key)
        number = _number(raw_value)
        if number is not None:
            return number
        source_row = row_by_number.get(row_number)
        if source_row is not None and col_number in period_column_set:
            index = period_columns.index(col_number)
            if index < len(source_row.values):
                return source_row.values[index]
        return 0.0

    try:
        return [cell_value(group.balance.row, col) for col in period_columns], False
    except (ArithmeticError, RecursionError, ValueError):
        baseline: list[float] = []
        cumulative_old_eta = 0.0
        for index, value in enumerate(group.balance.values):
            cumulative_old_eta += sum(row.values[index] for row in group.eta_rows)
            baseline.append(value - cumulative_old_eta)
        return baseline, True


def generate_raken_ctb(
    input_path: Path,
    output_path: Path,
    eta_output_path: Path,
    *,
    lead_days_by_vendor_code: Mapping[str, int] | None = None,
    default_lead_days: int = 15,
    eta_progress_callback: Callable[[], None] | None = None,
) -> dict[str, Any]:
    """Generate a CTB/ETA pair from one direct RAKEN CTB workbook."""
    layout = read_raken_ctb_layout(input_path)
    source_values = load_workbook(input_path, read_only=True, data_only=True, keep_links=False)
    source_formulas = load_workbook(input_path, read_only=True, data_only=False, keep_links=False)
    output_wb = Workbook()
    try:
        source_ws = source_values[layout.sheet_name]
        formula_ws = source_formulas[layout.sheet_name]
        target_ws = output_wb.active
        target_ws.title = layout.sheet_name
        periods = _periods(source_ws, layout)
        rows = _read_rows(source_ws, layout, periods)
        period_columns = [period.source_col for period in periods]
        copy_last_col = max(
            period_columns + [layout.row_type_col, layout.opo_col]
            + ([layout.moq_col] if layout.moq_col else [])
        )
        values_by_cell: dict[tuple[int, int], Any] = {}
        demand_rows = {row.row for row in rows if row.row_type == "demand"}
        for row_number, values in enumerate(
            source_ws.iter_rows(
                min_row=1,
                max_row=source_ws.max_row,
                max_col=copy_last_col,
                values_only=True,
            ),
            start=1,
        ):
            for col, value in enumerate(values, start=1):
                if row_number in demand_rows and col > layout.row_type_col:
                    number = _number(value)
                    if number is not None:
                        value = _round_quantity(number)
                values_by_cell[(row_number, col)] = value
                if value is not None:
                    target_ws.cell(row_number, col).value = value
        groups = _groups(rows)
        balance_formulas = _read_balance_formulas(
            formula_ws,
            rows,
            groups,
            period_columns,
            copy_last_col,
        )
        for (row_number, col), formula in balance_formulas.items():
            target_ws.cell(row_number, col).value = formula
        settings = {
            str(code).strip().casefold(): int(days)
            for code, days in (lead_days_by_vendor_code or {}).items()
        }
        if default_lead_days < 0:
            default_lead_days = 15
        for code in {row.vendor_code.casefold() for row in rows if row.vendor_code}:
            settings.setdefault(code, default_lead_days)

        all_schedules: dict[int, list[float]] = {}
        warnings: list[str] = []
        missing_moq_rows = {
            row.row
            for row in rows
            if row.row_type == "eta" and (row.moq is None or row.moq <= 0)
        }
        if missing_moq_rows:
            warnings.append(
                f"{len(missing_moq_rows)} 列 ETA 缺少 MOQ 資訊，已標註且不排程"
            )
        for group in groups:
            baseline, used_fallback = _formula_balance_baseline(
                group,
                rows,
                period_columns,
                balance_formulas,
                values_by_cell,
            )
            if used_fallback:
                warnings.append(
                    f"{group.balance.row} 列 Balance 公式無法解析，已用來源 Balance 扣除舊 ETA 估算排程基準"
                )
            schedules, group_warnings = _schedule_group(
                group,
                periods,
                settings,
                balance_baseline=baseline,
            )
            all_schedules.update(schedules)
            warnings.extend(group_warnings)

        for row in rows:
            if row.row_type == "demand":
                _write_period_values(target_ws, row.row, period_columns, row.values)
            elif row.row_type == "eta":
                generated_row = all_schedules.get(row.row, [0.0] * len(periods))
                _write_period_values(
                    target_ws,
                    row.row,
                    period_columns,
                    generated_row,
                    blank_zeros=True,
                )
                if row.row in missing_moq_rows and period_columns:
                    warning_cell = target_ws.cell(row.row, period_columns[0])
                    warning_cell.value = _MISSING_MOQ_MESSAGE
                    warning_cell.font = Font(color="FFFF0000")

        _apply_quantity_formats(target_ws, layout, source_ws.max_row)

        balance_border = Border(bottom=Side(style="medium", color="000000"))

        # Balance TTL is the actual section boundary. Keep individual material
        # Balance rows unruled, and extend the source's medium bottom rule
        # across the full CTB width only for each TTL summary row.
        for row in rows:
            if row.row_type != "balance" or not _is_ttl_balance(row):
                continue
            for col in range(1, copy_last_col + 1):
                target_ws.cell(row.row, col).border = balance_border

        # Direct RAKEN CTB output is self-contained: copy only the actual CTB
        # area, materialize period values, and omit the workbook's unrelated
        # source sheets plus accidental 16,000-column formula extensions.
        target_ws.freeze_panes = target_ws.cell(
            layout.header_row + 1,
            min(period_columns) if period_columns else copy_last_col,
        )
        target_ws.auto_filter.ref = (
            f"A{layout.header_row}:{get_column_letter(copy_last_col)}{source_ws.max_row}"
        )
        for col in range(1, copy_last_col + 1):
            target_ws.column_dimensions[get_column_letter(col)].width = 13
        output_path.parent.mkdir(parents=True, exist_ok=True)
        calculation = getattr(output_wb, "calculation", None)
        if calculation is not None:
            calculation.calcMode = "auto"
            calculation.fullCalcOnLoad = True
            calculation.forceFullCalc = True
        output_wb.save(output_path)

        eta_rows: list[EtaReportRow] = []
        for row in rows:
            schedule = all_schedules.get(row.row)
            if not schedule or not any(schedule):
                continue
            eta_rows.append(
                EtaReportRow(
                    model=row.part,
                    part_no=row.part,
                    po_remain=row.opo or 0,
                    vendor=row.vendor_code,
                    eta=schedule,
                )
            )
        write_eta_report(eta_output_path, periods, eta_rows)
        if eta_progress_callback:
            eta_progress_callback()
        return {
            "source": input_path,
            "output": output_path,
            "eta_output": eta_output_path,
            "sheet": layout.sheet_name,
            "periods": len(periods),
            "groups": len(groups),
            "demand_rows": sum(row.row_type == "demand" for row in rows),
            "eta_rows": sum(row.row_type == "eta" for row in rows),
            "balance_rows": len(groups),
            "generated_eta_rows": len(eta_rows),
            "missing_moq_eta_rows": len(missing_moq_rows),
            "warnings": tuple(dict.fromkeys(warnings)),
            "vendor_codes": tuple(code for code, _supplier in read_raken_ctb_vendor_codes(input_path)),
        }
    finally:
        source_values.close()
        source_formulas.close()
        output_wb.close()

