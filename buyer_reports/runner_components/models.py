"""Small state objects shared by the report runner components."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class RunContext:
    name: str
    input_dir: Path
    out_dir: Path
    dps_mode: str
    pp_mode: str
    dps_pp_dps_weeks_ahead: int
    dps_pp_dps_weeks_source: str
    dps_pp_late_dps_mode: str
    dps_drop_zero_total_rows: bool
    dps_trim_trailing_zero_dates: bool
    legacy: bool = False

    @property
    def label(self) -> str:
        return self.name if self.name else "預設"
