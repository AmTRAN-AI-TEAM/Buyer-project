"""Shared data models used by CTB generation and adapters."""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from typing import Any


@dataclass(frozen=True)
class Period:
    label: str
    start: dt.date | None
    header1: str
    header2: str
    header3: str
    header4: str
    source_col: int


@dataclass(frozen=True)
class DpsPpDemandRow:
    source_row: int
    parent: str
    demand: list[float]


@dataclass
class BomRow:
    source_row: int
    category: str
    parent: str
    child: str
    use: float
    remark: str
    vendor: str
    demand: list[float]
    org: str = ""
    control_pn: str = ""
    moq: str = ""
    allocation: Any = None
    use_display: Any = None


@dataclass
class ShortageRecord:
    part: str
    description: str = ""
    buyer: str = ""
    planner: str = ""
    lead_time: str = ""
    po_remain: float = 0.0
    over_shortage: float = 0.0
    hld: float = 0.0
    bor_mm: float = 0.0
    overshortage1: float = 0.0


@dataclass
class OpenPoRecord:
    source_row: int
    key: str
    item: str
    supplier: str
    supplier_site: str
    quantity_due: float
    need_by_date: dt.date | None
    vendor: str = ""


@dataclass
class CtbPart:
    part: str
    category: str = ""
    model: str = ""
    vendor: str = ""
    demand: list[float] = field(default_factory=list)
    bom_rows: list[BomRow] = field(default_factory=list)
    shortage: ShortageRecord | None = None
    open_po: list[OpenPoRecord] = field(default_factory=list)
    calculation_blank: bool = False
    placeholder_reason: str = ""
