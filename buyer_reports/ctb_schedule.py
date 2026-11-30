"""Compatibility facade for CTB scheduling."""

from .ctb_components.schedule import (
    AVTC_ETA_LEAD_DAYS,
    AVTC_TEMPLATE_FIRST_PERIOD_COL,
    CTB_FIRST_PERIOD_COL,
    ETA_LEAD_DAYS,
    avtc_eta_lead_days,
    avtc_eta_schedule_for_template_rows,
    eta_schedule_for_records,
    period_index_for_date,
)

__all__ = [
    "AVTC_ETA_LEAD_DAYS",
    "AVTC_TEMPLATE_FIRST_PERIOD_COL",
    "CTB_FIRST_PERIOD_COL",
    "ETA_LEAD_DAYS",
    "avtc_eta_lead_days",
    "avtc_eta_schedule_for_template_rows",
    "eta_schedule_for_records",
    "period_index_for_date",
]
