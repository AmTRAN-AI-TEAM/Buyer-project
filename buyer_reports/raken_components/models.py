"""RAKEN source-side records."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any


@dataclass(frozen=True)
class RakenGroup:
    source_row: int
    part: str
    model: str
    remark: str
    use_value: Any
    org: str
    control_pn: str
    moq: str
    allocation: Any = None


@dataclass(frozen=True)
class RakenDetail:
    source_row: int
    part: str
    use: float
    model: str
    remark: str
    org: str
    control_pn: str
    moq: str
    allocation: Any = None
    use_value: Any = None


@dataclass(frozen=True)
class RakenAllocation:
    source_row: int
    part: str
    allocation: Any


@dataclass(frozen=True)
class RakenChildSpec:
    part: str
    use: float
    source_row: int
    model: str
    remark: str
    org: str
    control_pn: str
    moq: str
    allocation: Any = None
    use_value: Any = None


@dataclass(frozen=True)
class RakenDemandEntry:
    source_row: int
    parent: str
    part: str
    model: str
    vendor: str
    use_value: Any = None
    use: float | None = None
