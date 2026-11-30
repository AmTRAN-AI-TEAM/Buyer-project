"""Pure CTB ETA scheduling calculations."""

from __future__ import annotations

import datetime as dt
from collections import defaultdict
from typing import Any, Mapping, Sequence

from ..common import DEFAULT_CTB_ETA_LEAD_DAYS, clean_number, numeric
from .models import OpenPoRecord, Period


CTB_FIRST_PERIOD_COL = 14
AVTC_TEMPLATE_FIRST_PERIOD_COL = 17
ETA_LEAD_DAYS = DEFAULT_CTB_ETA_LEAD_DAYS
AVTC_ETA_LEAD_DAYS = {"set": 14, "smt": 28, "jit": 7}


def period_index_for_date(periods: Sequence[Period], date: dt.date | None) -> int | None:
    if not periods:
        return None
    dated = [(idx, period.start) for idx, period in enumerate(periods) if period.start is not None]
    if not dated:
        return None
    if date is None:
        return dated[-1][0]
    for idx, start in dated:
        if start >= date:
            return idx
    return dated[-1][0]


def _supplier_site_key(value: Any) -> str:
    return "" if value is None else str(value).strip().casefold()


def _project_balance_values(
    periods: Sequence[Period],
    demand: Sequence[float],
    eta: Sequence[float],
    other: Sequence[float],
    over_shortage: float,
    initial_sum_cols: tuple[int, int] | None = None,
    period_start_col: int = CTB_FIRST_PERIOD_COL,
) -> list[float]:
    if not periods:
        return []

    def value_at(values: Sequence[float], idx: int) -> float:
        return numeric(values[idx]) if idx < len(values) else 0.0

    if initial_sum_cols is None:
        initial_indices = range(1, len(periods))
    else:
        initial_indices = (
            idx
            for idx in range(len(periods))
            if initial_sum_cols[0] <= period_start_col + idx <= initial_sum_cols[1]
        )
    balances = [numeric(over_shortage)]
    balances[0] += sum(value_at(demand, idx) for idx in initial_indices)
    for idx in range(1, len(periods)):
        balances.append(
            balances[idx - 1]
            + value_at(eta, idx - 1)
            - value_at(demand, idx)
            - value_at(other, idx)
        )
    return balances


def eta_schedule_for_records(
    periods: Sequence[Period],
    records: Sequence[OpenPoRecord],
    *,
    demand: Sequence[float] | None = None,
    over_shortage: float = 0.0,
    other: Sequence[float] | None = None,
    initial_sum_cols: tuple[int, int] | None = None,
    period_start_col: int = CTB_FIRST_PERIOD_COL,
    default_lead_days: int = ETA_LEAD_DAYS,
    lead_days_by_supplier_site: Mapping[str, int] | None = None,
) -> dict[str, list[float]]:
    schedules: dict[str, list[float]] = defaultdict(lambda: [0.0] * len(periods))
    if not periods:
        return schedules

    demand_values = list(demand) if demand is not None else [0.0] * len(periods)
    other_values = list(other) if other is not None else [0.0] * len(periods)
    scheduled_eta = [0.0] * len(periods)

    for record in records:
        balance_values = _project_balance_values(
            periods, demand_values, scheduled_eta, other_values,
            over_shortage, initial_sum_cols, period_start_col,
        )
        negative_idx = next(
            (idx for idx, balance in enumerate(balance_values) if balance < 0),
            None,
        )
        if negative_idx is None:
            idx = period_index_for_date(periods, record.need_by_date)
        else:
            shortage_date = periods[negative_idx].start
            lead_days = default_lead_days
            if lead_days_by_supplier_site:
                lead_days = lead_days_by_supplier_site.get(
                    _supplier_site_key(record.supplier_site), default_lead_days,
                )
            target_date = (
                shortage_date - dt.timedelta(days=lead_days)
                if shortage_date is not None else record.need_by_date
            )
            idx = period_index_for_date(periods, target_date)
        if idx is None:
            continue
        schedules[record.key][idx] += record.quantity_due
        scheduled_eta[idx] += record.quantity_due
    return schedules


def _avtc_eta_type_key(value: Any) -> str:
    return "" if value is None else str(value).strip().casefold()


def avtc_eta_lead_days(value: Any) -> int | None:
    """Map an AVTC CTB category to its scheduling lead time.

    Some buyer CTB files use ``PD2`` or combined labels instead of the
    standard ``SMT`` / ``SET`` / ``JIT`` values.  PD2 is handled as SMT,
    including labels such as ``PD2&SET``.  ``AV BAR`` is a SET item.  Values
    that do not identify one of these categories are intentionally ignored.
    """
    key = _avtc_eta_type_key(value)
    if not key:
        return None
    if "smt" in key or "pd2" in key:
        return AVTC_ETA_LEAD_DAYS["smt"]
    if "jit" in key:
        return AVTC_ETA_LEAD_DAYS["jit"]
    if "set" in key or "av bar" in key:
        return AVTC_ETA_LEAD_DAYS["set"]
    return None


def avtc_eta_schedule_for_template_rows(
    periods: Sequence[Period],
    eta_rows: Sequence[tuple[int, str, str]],
    *,
    demand: Sequence[float] | None = None,
    other: Sequence[float] | None = None,
    over_shortage: float = 0.0,
    initial_sum_cols: tuple[int, int] | None = None,
    period_start_col: int = AVTC_TEMPLATE_FIRST_PERIOD_COL,
) -> dict[int, list[float]]:
    """Schedule the first negative Balance using SET/SMT/JIT lead days."""
    schedules = {row_idx: [0.0] * len(periods) for row_idx, _key, _eta_type in eta_rows}
    if not periods or not eta_rows:
        return schedules

    demand_values = list(demand) if demand is not None else [0.0] * len(periods)
    other_values = list(other) if other is not None else [0.0] * len(periods)
    balance_values = _project_balance_values(
        periods, demand_values, [0.0] * len(periods), other_values,
        over_shortage, initial_sum_cols, period_start_col,
    )
    negative_idx = next(
        (idx for idx, balance in enumerate(balance_values) if balance < 0),
        None,
    )
    if negative_idx is None:
        return schedules

    target_row = None
    lead_days = None
    for row_idx, key, eta_type in eta_rows:
        if not str(key).strip():
            continue
        candidate_days = avtc_eta_lead_days(eta_type)
        if candidate_days is not None:
            target_row = row_idx
            lead_days = candidate_days
            break
    if target_row is None or lead_days is None:
        return schedules

    shortage_quantity = abs(numeric(balance_values[negative_idx]))
    shortage_date = periods[negative_idx].start
    if shortage_quantity <= 0 or shortage_date is None:
        return schedules
    target_idx = period_index_for_date(
        periods, shortage_date - dt.timedelta(days=lead_days)
    )
    if target_idx is not None:
        schedules[target_row][target_idx] = clean_number(shortage_quantity)
    return schedules
