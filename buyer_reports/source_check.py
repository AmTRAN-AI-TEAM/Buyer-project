"""Non-destructive input checks used by the desktop workflow.

The report runner remains the source of truth for processing.  This module only
looks at the files that the selected workflow would use and reports whether the
runner can recognise them, so the GUI can stop before a partially valid run.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from .ctb import validate_avtc_ctb_date_order, workbook_is_avtc_schedulable_template
from .common import load_sheet_detection_config
from .dps import read_dps_data
from .pp import read_pp_data
from .raken_adapter import find_raken_reference_workbook, find_raken_shortage_workbook


@dataclass(frozen=True)
class SourceCheck:
    """One row displayed in the input checklist."""

    key: str
    label: str
    status: str  # checking, ok, warning, missing, error
    detail: str
    paths: tuple[Path, ...] = ()

    @property
    def blocks_run(self) -> bool:
        return self.status in {"missing", "error"}


def _excel_files(folder: Path) -> list[Path]:
    if not folder.is_dir():
        return []
    return [
        path
        for path in sorted(folder.iterdir())
        if path.is_file()
        and path.suffix.lower() == ".xlsx"
        and not path.name.startswith("~$")
    ]


def _named_candidates(folder: Path, needles: Iterable[str]) -> list[Path]:
    normalized = tuple(needle.casefold() for needle in needles)
    return [
        path
        for path in _excel_files(folder)
        if any(needle in path.name.casefold() for needle in normalized)
    ]


def _check_dps(folder: Path, config: dict) -> SourceCheck:
    candidates = _named_candidates(folder, ("dps",))
    if not candidates:
        return SourceCheck(
            "dps",
            "DPS 原始檔",
            "missing",
            "找不到檔名含 DPS 的 Excel；目前 DPS+PP 流程以檔名辨識來源。",
        )

    valid: list[Path] = []
    errors: list[str] = []
    for path in candidates:
        try:
            read_dps_data(
                path,
                sheet_keywords=config["dps_sheet_keywords"],
                part_number_headers=config["dps_part_number_headers"],
            )
            valid.append(path)
        except Exception as exc:  # noqa: BLE001 - checklist should show all bad candidates
            errors.append(f"{path.name}：{exc}")
    if not valid:
        return SourceCheck("dps", "DPS 原始檔", "error", "；".join(errors), tuple(candidates))
    detail = f"找到 {len(valid)} 份可讀取 DPS（{valid[0].name}）"
    if errors:
        detail += f"；另有 {len(errors)} 份格式不符，執行時會略過"
    return SourceCheck("dps", "DPS 原始檔", "ok", detail, tuple(valid))


def _check_pp(folder: Path, config: dict) -> SourceCheck:
    candidates = _named_candidates(folder, ("pp",))
    if not candidates:
        return SourceCheck(
            "pp",
            "PP 原始檔",
            "missing",
            "找不到檔名含 PP 的 Excel；目前 DPS+PP 流程以檔名辨識來源。",
        )

    valid: list[Path] = []
    errors: list[str] = []
    for path in candidates:
        try:
            read_pp_data(
                path,
                sheet_keywords=config["pp_sheet_keywords"],
                part_number_keywords=config["pp_part_number_field_keywords"],
            )
            valid.append(path)
        except Exception as exc:  # noqa: BLE001 - checklist should show all bad candidates
            errors.append(f"{path.name}：{exc}")
    if not valid:
        return SourceCheck("pp", "PP 原始檔", "error", "；".join(errors), tuple(candidates))
    detail = f"找到 {len(valid)} 份可讀取 PP（{valid[0].name}）"
    if errors:
        detail += f"；另有 {len(errors)} 份格式不符，執行時會略過"
    return SourceCheck("pp", "PP 原始檔", "ok", detail, tuple(valid))


def _check_ctb(folder: Path) -> SourceCheck:
    candidates = _excel_files(folder)
    valid: list[Path] = []
    date_errors: list[str] = []
    for path in candidates:
        if not workbook_is_avtc_schedulable_template(path):
            continue
        errors = validate_avtc_ctb_date_order(path)
        if errors:
            date_errors.append(f"{path.name}：" + "；".join(errors))
            continue
        valid.append(path)
    if date_errors:
        return SourceCheck(
            "ctb",
            "CTB 排程原檔",
            "error",
            "日期期間順序錯誤，請修正後重新檢查：" + "；".join(date_errors),
            tuple(candidates),
        )
    if valid:
        return SourceCheck(
            "ctb",
            "CTB 排程原檔",
            "ok",
            f"找到可排程 CTB：{valid[0].name}（已辨識日期、類別與 Demand/ETA/Other/Balance 核心結構）",
            tuple(valid),
        )
    if not candidates:
        detail = "找不到 Excel；請放入含 CTB 工作表且含排程核心欄位的檔案。"
    else:
        detail = "找到 Excel，但沒有任何檔案符合 CTB 排程格式（日期、類別、Demand/ETA/Other/Balance）。"
    return SourceCheck("ctb", "CTB 排程原檔", "missing", detail, tuple(candidates))


def _check_raken_reference(folder: Path) -> SourceCheck:
    try:
        path = find_raken_reference_workbook(folder)
    except Exception as exc:  # noqa: BLE001 - display the actionable reason
        return SourceCheck("raken-reference", "RAKEN 參考檔", "missing", str(exc))
    return SourceCheck(
        "raken-reference",
        "RAKEN 參考檔",
        "ok",
        f"已辨識 demand + PO 工作表：{path.name}",
        (path,),
    )


def _check_raken_shortage(folder: Path) -> SourceCheck:
    try:
        path = find_raken_shortage_workbook(folder)
    except Exception as exc:  # noqa: BLE001 - display the actionable reason
        return SourceCheck("raken-shortage", "RAKEN shortage 檔", "missing", str(exc))
    return SourceCheck(
        "raken-shortage",
        "RAKEN shortage 檔",
        "ok",
        f"已辨識 over shortage 工作表：{path.name}",
        (path,),
    )


def check_sources(customer: str, mode: str, input_root: Path) -> tuple[SourceCheck, ...]:
    """Return the checklist for one selected workflow.

    ``mode`` is only relevant to AVTC.  All checks are read-only and deliberately
    use the same recognisers as the report generation code.
    """

    customer_key = customer.strip().casefold()
    config = load_sheet_detection_config(input_root.parent)
    if customer_key == "avtc":
        folder = input_root / "AVTC" / ("CTB" if mode == "ctb" else "DPS_PP")
        if mode == "ctb":
            return (_check_ctb(folder),)
        return (_check_dps(folder, config), _check_pp(folder, config))
    if customer_key == "raken":
        folder = input_root / "RAKEN"
        return (_check_raken_reference(folder), _check_raken_shortage(folder))
    return (
        SourceCheck("customer", "工廠", "error", f"不支援的工廠選擇：{customer}"),
    )


__all__ = ["SourceCheck", "check_sources"]
