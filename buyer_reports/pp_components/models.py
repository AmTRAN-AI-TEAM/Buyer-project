"""PP layout metadata."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class LayoutInfo:
    labels: list[str] | None
    customers: list[str]
    hidden_labels: list[str]
