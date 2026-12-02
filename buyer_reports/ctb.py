"""CTB report generation."""

from __future__ import annotations

import datetime as dt
from html import escape as html_escape
from html import unescape as html_unescape
import os
import posixpath
import re
import tempfile
import zipfile
from collections import Counter, defaultdict
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Callable, Iterator, Mapping, Sequence
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

from .common import (
    autosize,
    clean_number,
    copy_cell_format,
    copy_column_layout,
    copy_row_layout,
    DEFAULT_CTB_ETA_LEAD_DAYS,
    normalize_label,
    normalize_part_number,
    numeric,
    set_filter_to_used_range,
    unhide_workbook_columns,
    write_number_cell,
    write_text_cell,
)
from .dps_pp import week_label_for_date
from .eta import EtaReportRow, write_eta_report, write_eta_reports
from .ctb_models import (
    BomRow,
    CtbPart,
    DpsPpDemandRow,
    OpenPoRecord,
    Period,
    ShortageRecord,
)
from .ctb_schedule import (
    avtc_eta_lead_days,
    avtc_eta_schedule_for_template_rows,
    eta_schedule_for_records,
    period_index_for_date,
)
from .ctb_components.sources import (
    _month_label,
    _parse_date,
    read_bom_rows,
    read_dps_pp,
    read_dps_pp_rows,
    read_open_po,
    read_over_shortage,
)

CTB_OUTPUT_NAME = "CTB.xlsx"
CTB_SHEET = "CTB"
# AVTC 來源檔曾使用過「CTB-排程」作為人工版型工作表名稱；兩者內容用途相同。
CTB_TEMPLATE_SHEET_NAMES = (CTB_SHEET, "CTB-排程")
CTB_TEMPLATE_FILE_KEYWORD = "CTB"
CTB_TEMPLATE_SHEET_KEYWORD = "CTB"
# AVTC 固定使用 1123 版型：P 欄是 row type，Q 欄開始是期間。
# 這組欄位只供 AVTC template flow 使用；RAKEN 有自己的欄位定義。
AVTC_TEMPLATE_TYPE_COL = 5       # SET / SMT / JIT
AVTC_TEMPLATE_LT_COL = 6        # LT
AVTC_TEMPLATE_MOQ_COL = 7       # MOQ（目前只保留，不參與計算）
AVTC_TEMPLATE_CODE_COL = 8       # Supplier site / Code
AVTC_TEMPLATE_VENDOR_COL = 10    # Vendor
AVTC_TEMPLATE_OVER_SHORTAGE_COL = 13  # M
AVTC_TEMPLATE_PO_REMAIN_COL = 14      # N
AVTC_TEMPLATE_TOTAL_COL = 15          # O
AVTC_TEMPLATE_ROW_TYPE_COL = 16       # P / ETA目標
AVTC_TEMPLATE_FIRST_PERIOD_COL = 17   # Q
CTB_BOM_SHEET = "BOM1"
CTB_OVER_SHORTAGE_SHEET = "over shortage"
CTB_OPEN_PO_SHEET = "open po"
CTB_DPS_PP_SHEET = "DPS+PP"
# The fixed AVTC workbook's BOM1 formulas use the embedded DPS/PP/DPS+PP
# sheets.  They are small formula dependencies, not additional external
# inputs, and must remain in the filtered workbook for Excel/Calc recalculation.
CTB_FORMULA_DEPENDENCY_SHEETS = ("DPS", "PP", CTB_DPS_PP_SHEET)
# 保留舊版程式新建 CTB 版面的欄位常數；AVTC 未來固定走 template flow。
CTB_ROW_TYPE_COL = 13
CTB_FIRST_PERIOD_COL = 14
ETA_LEAD_DAYS = DEFAULT_CTB_ETA_LEAD_DAYS
CTB_OVER_SHORTAGE_COL = 10
CTB_PO_REMAIN_COL = 11
CTB_TOTAL_COL = 12
AVTC_ETA_LEAD_DAYS = {
    "set": 14,
    "smt": 28,
    "jit": 7,
}
NEGATIVE_FONT_COLOR = "FFFF0000"
WEEKDAY_LABELS = {
    "mon",
    "monday",
    "tue",
    "tues",
    "tuesday",
    "wed",
    "wednesday",
    "thu",
    "thur",
    "thurs",
    "thursday",
    "fri",
    "friday",
    "sat",
    "saturday",
    "sun",
    "sunday",
}
MONTH_PERIOD_KEY_RE = re.compile(r"^[a-z]{3}\d{2}(?:fcst)?$")
WEEK_PERIOD_KEY_RE = re.compile(r"^wk\d{1,2}$")


def _sheet_name(wb, target: str) -> str | None:
    target_norm = normalize_label(target)
    return next((name for name in wb.sheetnames if normalize_label(name) == target_norm), None)


def _first_sheet_name(wb, targets: Sequence[str]) -> str | None:
    for target in targets:
        name = _sheet_name(wb, target)
        if name is not None:
            return name
    return None


def _ctb_template_sheet_name(wb) -> str | None:
    names = _ctb_template_sheet_names(wb)
    return names[0] if names else None


def _ctb_template_sheet_names(wb) -> tuple[str, ...]:
    """Return all workbook sheets whose names identify them as CTB sheets."""
    keyword = normalize_label(CTB_TEMPLATE_SHEET_KEYWORD)
    matches = [
        sheet_name
        for sheet_name in wb.sheetnames
        if keyword in normalize_label(sheet_name)
    ]
    prioritized = [
        sheet_name
        for target in CTB_TEMPLATE_SHEET_NAMES
        for sheet_name in matches
        if normalize_label(sheet_name) == normalize_label(target)
    ]
    return tuple(dict.fromkeys(prioritized + matches))


_OOXML_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_OOXML_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_MARKUP_COMPATIBILITY_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_X15_NS = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
_X15AC_NS = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"
_WORKSHEET_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
)
_CALC_CHAIN_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain"
)


def _xml_local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _workbook_rel_target_part(target: str) -> str:
    """Resolve a workbook relationship target to an XLSX ZIP member path."""
    target = target.replace("\\", "/")
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join("xl", target))


def _serialize_xml(root: ET.Element, default_namespace: str) -> bytes:
    ET.register_namespace("", default_namespace)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _create_ctb_required_workbook(source_path: Path, destination_path: Path) -> None:
    """Create a small XLSX view containing CTB and its formula dependencies.

    The source workbook can contain a very large manual-comparison sheet.  Using
    openpyxl to load that workbook in normal mode makes it parse every worksheet,
    even though CTB only needs a small set of calculation sheets.  Filtering the
    XLSX package directly avoids parsing or copying the large worksheet while
    leaving the source file untouched.
    """
    required_sheet_names = {
        normalize_label(CTB_BOM_SHEET),
        normalize_label(CTB_OVER_SHORTAGE_SHEET),
        normalize_label(CTB_OPEN_PO_SHEET),
        *(normalize_label(name) for name in CTB_FORMULA_DEPENDENCY_SHEETS),
        *(normalize_label(name) for name in CTB_TEMPLATE_SHEET_NAMES),
    }

    workbook_xml_name = "xl/workbook.xml"
    workbook_rels_name = "xl/_rels/workbook.xml.rels"
    content_types_name = "[Content_Types].xml"
    calc_chain_part = "xl/calcChain.xml"

    with zipfile.ZipFile(source_path, "r") as source_zip:
        workbook_root = ET.fromstring(source_zip.read(workbook_xml_name))
        rels_root = ET.fromstring(source_zip.read(workbook_rels_name))
        content_types_root = ET.fromstring(source_zip.read(content_types_name))

        sheets_node = next(
            (node for node in workbook_root if _xml_local_name(node.tag) == "sheets"),
            None,
        )
        if sheets_node is None:
            raise SystemExit(f"{source_path.name} 找不到 XLSX sheets 定義")

        sheet_nodes = list(sheets_node)
        kept_sheet_indexes: dict[int, int] = {}
        dropped_sheet_rel_ids: set[str] = set()
        kept_sheet_names: list[str] = []
        for old_index, sheet_node in enumerate(sheet_nodes):
            sheet_name = normalize_label(sheet_node.attrib.get("name", ""))
            rel_id = sheet_node.attrib.get(f"{{{_OOXML_REL_NS}}}id", "")
            if (
                sheet_name in required_sheet_names
                or normalize_label(CTB_TEMPLATE_SHEET_KEYWORD) in sheet_name
            ):
                kept_sheet_indexes[old_index] = len(kept_sheet_names)
                kept_sheet_names.append(sheet_node.attrib.get("name", ""))
            elif rel_id:
                dropped_sheet_rel_ids.add(rel_id)
                sheets_node.remove(sheet_node)

        expected_sheet_names = {
            normalize_label(CTB_BOM_SHEET),
            normalize_label(CTB_OVER_SHORTAGE_SHEET),
            normalize_label(CTB_OPEN_PO_SHEET),
        }
        if not expected_sheet_names.issubset({normalize_label(name) for name in kept_sheet_names}):
            raise SystemExit(
                f"{source_path.name} 缺少 CTB 暫存檔所需工作表："
                f"{', '.join(sorted(expected_sheet_names))}"
            )
        if not any(
            normalize_label(CTB_TEMPLATE_SHEET_KEYWORD) in normalize_label(name)
            for name in kept_sheet_names
        ):
            raise SystemExit(f"{source_path.name} 找不到 CTB 版型工作表")

        # Re-index local worksheet names such as _xlnm._FilterDatabase after
        # removing the unused sheets.  Definitions belonging to removed sheets
        # are not useful in the temporary view and can point to invalid tabs.
        for node in list(workbook_root):
            if _xml_local_name(node.tag) != "definedNames":
                continue
            for defined_name in list(node):
                local_sheet_id = defined_name.attrib.get("localSheetId")
                if local_sheet_id is None:
                    continue
                try:
                    old_index = int(local_sheet_id)
                except ValueError:
                    node.remove(defined_name)
                    continue
                new_index = kept_sheet_indexes.get(old_index)
                if new_index is None:
                    node.remove(defined_name)
                else:
                    defined_name.set("localSheetId", str(new_index))

        for node in workbook_root.iter():
            if _xml_local_name(node.tag) != "workbookView":
                continue
            active_tab = node.attrib.get("activeTab")
            if active_tab is None:
                continue
            try:
                old_index = int(active_tab)
            except ValueError:
                node.attrib.pop("activeTab", None)
                continue
            node.set("activeTab", str(kept_sheet_indexes.get(old_index, 0)))

        dropped_parts: set[str] = {calc_chain_part}
        for rel in list(rels_root):
            rel_type = rel.attrib.get("Type", "")
            rel_id = rel.attrib.get("Id", "")
            target = rel.attrib.get("Target", "")
            if rel_id in dropped_sheet_rel_ids:
                dropped_parts.add(_workbook_rel_target_part(target))
                rels_root.remove(rel)
            elif rel_type == _CALC_CHAIN_REL_TYPE:
                rels_root.remove(rel)

        for part_name in tuple(dropped_parts):
            if not part_name.startswith("xl/worksheets/") or not part_name.endswith(".xml"):
                continue
            worksheet_name = part_name.rsplit("/", 1)[-1]
            dropped_parts.add(f"xl/worksheets/_rels/{worksheet_name}.rels")

        for node in list(content_types_root):
            part_name = node.attrib.get("PartName", "").lstrip("/")
            if part_name in dropped_parts:
                content_types_root.remove(node)

        ET.register_namespace("r", _OOXML_REL_NS)
        ET.register_namespace("mc", _MARKUP_COMPATIBILITY_NS)
        ET.register_namespace("x15", _X15_NS)
        ET.register_namespace("x15ac", _X15AC_NS)
        workbook_bytes = _serialize_xml(workbook_root, _OOXML_MAIN_NS)
        ET.register_namespace("", _PACKAGE_REL_NS)
        rels_bytes = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)
        content_types_bytes = _serialize_xml(content_types_root, _CONTENT_TYPES_NS)

        destination_path.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(destination_path, "w") as destination_zip:
            for info in source_zip.infolist():
                member_name = info.filename
                if member_name in dropped_parts:
                    continue
                if member_name == workbook_xml_name:
                    data = workbook_bytes
                elif member_name == workbook_rels_name:
                    data = rels_bytes
                elif member_name == content_types_name:
                    data = content_types_bytes
                else:
                    data = source_zip.read(info)
                destination_zip.writestr(info, data)


@contextmanager
def _temporary_ctb_source_view(
    bom_path: Path,
    open_po_path: Path,
    over_shortage_path: Path,
    template_path: Path,
) -> Iterator[tuple[Path, Path, Path, Path]]:
    """Yield CTB source paths, using a cleaned temporary workbook when shared."""
    source_paths = (bom_path, open_po_path, over_shortage_path, template_path)
    resolved_paths = {path.resolve() for path in source_paths}
    if len(resolved_paths) != 1:
        yield source_paths
        return

    source_path = source_paths[0]
    with tempfile.TemporaryDirectory(prefix="buyer-reports-ctb-") as temp_dir:
        filtered_path = Path(temp_dir) / f"{source_path.stem}-ctb-required.xlsx"
        _create_ctb_required_workbook(source_path, filtered_path)
        yield (filtered_path, filtered_path, filtered_path, filtered_path)


def workbook_has_sheet(path: Path, sheet_name: str) -> bool:
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001 - caller treats unreadable files as non-candidates
        return False
    try:
        return _sheet_name(wb, sheet_name) is not None
    finally:
        wb.close()


def workbook_has_any_sheet(path: Path, sheet_names: Sequence[str]) -> bool:
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001 - caller treats unreadable files as non-candidates
        return False
    try:
        return _first_sheet_name(wb, sheet_names) is not None
    finally:
        wb.close()


def workbook_has_ctb_template_sheet(path: Path) -> bool:
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001 - caller treats unreadable files as non-candidates
        return False
    try:
        return bool(_ctb_template_sheet_names(wb))
    finally:
        wb.close()


def workbook_is_ctb_template(path: Path) -> bool:
    return (
        path.is_file()
        and path.suffix.lower() == ".xlsx"
        and not path.name.startswith("~$")
        and CTB_TEMPLATE_FILE_KEYWORD.casefold() in path.name.casefold()
        and workbook_has_ctb_template_sheet(path)
    )


def _is_fixed_avtc_template_sheet(ws) -> bool:
    type_header = normalize_label(ws.cell(4, AVTC_TEMPLATE_TYPE_COL).value)
    moq_header = normalize_label(ws.cell(4, AVTC_TEMPLATE_MOQ_COL).value)
    row_type_header = normalize_label(ws.cell(4, AVTC_TEMPLATE_ROW_TYPE_COL).value)
    return (
        "smt" in type_header
        and "set" in type_header
        and "jit" in type_header
        and moq_header == "moq"
        and "eta" in row_type_header
        and _parse_date(ws.cell(4, AVTC_TEMPLATE_FIRST_PERIOD_COL).value) is not None
    )


def workbook_is_fixed_avtc_template(path: Path) -> bool:
    if not workbook_is_ctb_template(path):
        return False
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001 - caller treats unreadable files as non-candidates
        return False
    try:
        return any(
            _is_fixed_avtc_template_sheet(wb[sheet_name])
            for sheet_name in _ctb_template_sheet_names(wb)
        )
    finally:
        wb.close()


def _flexible_ctb_row_type(value: Any) -> str:
    """Normalize CTB row labels by meaning instead of exact spelling."""
    text = _cell_text(value).casefold()
    if text == "po balance" or text.startswith("po balance "):
        return ""
    if text.startswith("demand"):
        return "demand"
    if text.startswith("eta"):
        return "eta"
    if text.startswith("other"):
        return "other"
    if text.startswith("balance"):
        return "balance"
    return ""


def _header_text(value: Any) -> str:
    return _cell_text(value).casefold().replace("_", " ")


def _header_column(
    rows: Sequence[Sequence[Any]],
    *,
    exact: Sequence[str] = (),
    contains: Sequence[str] = (),
    max_col: int,
) -> int | None:
    exact_keys = {_header_text(value) for value in exact}
    contains_keys = tuple(_header_text(value) for value in contains)
    for row in rows:
        for index, value in enumerate(row[:max_col], start=1):
            text = _header_text(value)
            if text in exact_keys:
                return index
    for row in rows:
        for index, value in enumerate(row[:max_col], start=1):
            text = _header_text(value)
            if text and any(key in text for key in contains_keys):
                return index
    return None


def _detect_flexible_avtc_layout(ws) -> dict[str, Any] | None:
    """Detect the small set of columns needed by alternate AVTC CTB layouts.

    The buyer-provided CTB files are not all the fixed 1123 layout.  They do,
    however, share a date header row, a category column, a row-type column and
    the four rows needed for scheduling.  This detector deliberately ignores
    the rest of the workbook.
    """
    max_header_row = min(ws.max_row, 10)
    header_rows: list[list[Any]] = []
    best_date_row = None
    best_date_cols: list[int] = []
    for row_number, row in enumerate(
        ws.iter_rows(min_row=1, max_row=max_header_row, values_only=True),
        start=1,
    ):
        values = list(row)
        header_rows.append(values)
        date_cols = [
            index
            for index, value in enumerate(values, start=1)
            if _parse_date(value) is not None
        ]
        if len(date_cols) > len(best_date_cols):
            best_date_row = row_number
            best_date_cols = date_cols

    if best_date_row is None or len(best_date_cols) < 3:
        return None
    period_start_col = min(best_date_cols)
    period_end_col = max(best_date_cols)
    scan_max_col = max(period_start_col - 1, 1)

    data_rows: list[list[Any]] = []
    for row in ws.iter_rows(
        min_row=best_date_row + 1,
        max_col=scan_max_col,
        values_only=True,
    ):
        data_rows.append(list(row))

    row_type_counts = [0] * scan_max_col
    category_counts = [0] * scan_max_col
    for row in data_rows:
        for index, value in enumerate(row[:scan_max_col]):
            if _flexible_ctb_row_type(value):
                row_type_counts[index] += 1
            if avtc_eta_lead_days(value) is not None:
                category_counts[index] += 1

    row_type_col = (
        max(range(scan_max_col), key=row_type_counts.__getitem__) + 1
        if max(row_type_counts, default=0) > 0
        else None
    )
    category_col = _header_column(
        header_rows,
        contains=("SMT", "JIT"),
        max_col=scan_max_col,
    )
    if category_col is None and max(category_counts, default=0) > 0:
        category_col = max(range(scan_max_col), key=category_counts.__getitem__) + 1

    part_col = _header_column(
        header_rows,
        exact=("Part number", "Item", "Part No", "料号"),
        contains=("part number", "part no", "item", "料号"),
        max_col=scan_max_col,
    )
    model_col = _header_column(
        header_rows,
        exact=("Model",),
        contains=("model",),
        max_col=scan_max_col,
    )
    vendor_col = _header_column(
        header_rows,
        exact=("Vendor", "厂商"),
        contains=("vendor", "厂商"),
        max_col=scan_max_col,
    )
    po_col = _header_column(
        header_rows,
        exact=("PO", "Open PO", "PO Remain"),
        contains=("open po", "po remain", "po"),
        max_col=scan_max_col,
    )

    row_type_values = Counter(
        _flexible_ctb_row_type(row[row_type_col - 1])
        for row in data_rows
        if row_type_col is not None and len(row) >= row_type_col
    )
    required_types = {"demand", "eta", "other", "balance"}
    if (
        row_type_col is None
        or category_col is None
        or not required_types.issubset(row_type_values)
    ):
        return None

    return {
        "sheet_name": ws.title,
        "date_header_row": best_date_row,
        "period_columns": tuple(best_date_cols),
        "period_start_col": period_start_col,
        "period_end_col": period_end_col,
        "row_type_col": row_type_col,
        "category_col": category_col,
        "part_col": part_col,
        "model_col": model_col or part_col,
        "vendor_col": vendor_col,
        "po_col": po_col,
        "row_type_counts": dict(row_type_values),
    }


def validate_avtc_ctb_date_order(path: Path) -> tuple[str, ...]:
    """Return date-order errors found in every schedulable CTB sheet.

    The source workbook is only read.  Date headers are part of the input
    contract because ETA back-scheduling depends on a chronological period
    sequence; silently falling back to the first visible period would produce
    a misleading ETA when a year was entered incorrectly.
    """
    try:
        wb = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    except Exception:  # noqa: BLE001 - the normal structure check reports unreadable files
        return ()

    errors: list[str] = []
    try:
        for sheet_name in _ctb_template_sheet_names(wb):
            ws = wb[sheet_name]
            layout = _detect_flexible_avtc_layout(ws)
            if layout is None:
                continue
            date_row = int(layout["date_header_row"])
            period_columns = tuple(layout["period_columns"])
            previous_column = previous_date = None
            for column in period_columns:
                current_date = _parse_date(ws.cell(date_row, column).value)
                if current_date is None:
                    continue
                if previous_date is not None and current_date < previous_date:
                    errors.append(
                        f"{sheet_name.strip()}：第 {date_row} 列日期從 "
                        f"{get_column_letter(previous_column)}={previous_date.isoformat()} "
                        f"倒退到 {get_column_letter(column)}={current_date.isoformat()}"
                    )
                previous_column = column
                previous_date = current_date
    finally:
        wb.close()
    return tuple(errors)


def workbook_has_avtc_ctb_core_layout(path: Path) -> bool:
    """Return whether a CTB workbook has the shared scheduling structure.

    The workbook may use any column positions or header-row number.  The only
    name-based requirements remain the CTB filename and CTB-related sheet,
    which keep unrelated Excel files out of the CTB input folder.
    """
    if not workbook_is_ctb_template(path):
        return False
    try:
        wb = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    except Exception:  # noqa: BLE001 - caller treats unreadable files as non-candidates
        return False
    try:
        return any(
            _detect_flexible_avtc_layout(wb[sheet_name]) is not None
            for sheet_name in _ctb_template_sheet_names(wb)
        )
    finally:
        wb.close()


def workbook_is_flexible_avtc_template(path: Path) -> bool:
    """Backward-compatible name for the shared core-layout detector."""
    return workbook_has_avtc_ctb_core_layout(path)


def workbook_is_avtc_schedulable_template(path: Path) -> bool:
    return workbook_has_avtc_ctb_core_layout(path)


def workbook_has_any_ctb_sheet(path: Path) -> bool:
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        return False
    try:
        return any(
            _sheet_name(wb, sheet_name) is not None
            for sheet_name in (CTB_BOM_SHEET, CTB_OPEN_PO_SHEET, CTB_OVER_SHORTAGE_SHEET)
        )
    finally:
        wb.close()


def has_ctb_input_candidates(input_dir: Path) -> bool:
    if not input_dir.is_dir():
        return False
    return any(
        path.is_file()
        and path.suffix.lower() == ".xlsx"
        and not path.name.startswith("~$")
        and workbook_has_any_ctb_sheet(path)
        for path in input_dir.glob("*.xlsx")
    )


def find_workbook_with_sheet(input_dir: Path, sheet_name: str, label: str) -> Path:
    candidates = [
        path
        for path in input_dir.glob("*.xlsx")
        if path.is_file()
        and not path.name.startswith("~$")
        and workbook_has_sheet(path, sheet_name)
    ]
    if not candidates:
        raise SystemExit(f"找不到 {label} 來源檔：{input_dir} 內需有工作表 {sheet_name!r}")
    candidates.sort(key=lambda path: path.stat().st_mtime, reverse=True)
    return candidates[0]


def find_optional_workbook_with_sheet(input_dir: Path, sheet_name: str) -> Path | None:
    candidates = [
        path
        for path in input_dir.glob("*.xlsx")
        if path.is_file()
        and not path.name.startswith("~$")
        and workbook_has_sheet(path, sheet_name)
    ]
    if not candidates:
        return None
    candidates.sort(key=lambda path: path.stat().st_mtime, reverse=True)
    return candidates[0]


def find_optional_workbook_with_sheets(
    input_dir: Path,
    sheet_names: Sequence[str],
) -> Path | None:
    candidates = [
        path
        for path in input_dir.glob("*.xlsx")
        if path.is_file()
        and not path.name.startswith("~$")
        and workbook_has_any_sheet(path, sheet_names)
    ]
    if not candidates:
        return None
    candidates.sort(key=lambda path: path.stat().st_mtime, reverse=True)
    return candidates[0]


def find_optional_ctb_template_workbook(input_dir: Path) -> Path | None:
    candidates = [
        path
        for path in input_dir.glob("*.xlsx")
        if workbook_is_avtc_schedulable_template(path)
    ]
    if not candidates:
        return None
    candidates.sort(key=lambda path: path.stat().st_mtime, reverse=True)
    return candidates[0]


def _format_use(value: float) -> str:
    cleaned = clean_number(value)
    return str(cleaned)


def _model_from_bom_rows(rows: Sequence[BomRow]) -> str:
    values = []
    seen = set()
    for row in rows:
        model = row.category.strip()
        if not model or model.casefold() == "#n/a":
            continue
        value = f"{model}*{_format_use(row.use)}"
        if value in seen:
            continue
        seen.add(value)
        values.append(value)
    return "/".join(values)


def _vendor_from_bom_rows(rows: Sequence[BomRow]) -> str:
    values = []
    seen = set()
    for row in rows:
        vendor = row.vendor.strip()
        if not vendor or vendor.casefold() == "#n/a":
            continue
        if vendor in seen:
            continue
        seen.add(vendor)
        values.append(vendor)
    return "+".join(values)


def _eta_key(part_no: str, supplier_site: str) -> str:
    return f"{part_no}{supplier_site}" if part_no or supplier_site else ""


def _supplier_site_key(value) -> str:
    return "" if value is None else str(value).strip().casefold()


def _vendor_candidates(value: Any) -> list[str]:
    text = "" if value is None else str(value).strip()
    if not text or text.casefold() == "#n/a":
        return []
    return [
        token.strip()
        for token in re.split(r"[+/,，、／]+", text)
        if token.strip()
    ]


def _fallback_vendor_from_part(part: CtbPart | None) -> str:
    if part is None:
        return ""
    candidates = _vendor_candidates(part.vendor)
    if len(candidates) == 1:
        return candidates[0]
    return part.vendor.strip()


def _read_template_eta_vendor_by_site(template_path: Path | None) -> dict[str, str]:
    if template_path is None:
        return {}
    try:
        wb = load_workbook(template_path, data_only=True)
    except Exception:  # noqa: BLE001 - vendor mapping is a best-effort hint
        return {}
    try:
        sheet_name = _ctb_template_sheet_name(wb)
        if sheet_name is None:
            return {}
        ws = wb[sheet_name]
        result: dict[str, str] = {}
        for row_idx in range(5, ws.max_row + 1):
            if _ctb_row_type(ws, row_idx).casefold() != "eta":
                continue
            supplier_site = "" if ws.cell(row_idx, AVTC_TEMPLATE_CODE_COL).value is None else str(ws.cell(row_idx, AVTC_TEMPLATE_CODE_COL).value).strip()
            vendor = "" if ws.cell(row_idx, AVTC_TEMPLATE_VENDOR_COL).value is None else str(ws.cell(row_idx, AVTC_TEMPLATE_VENDOR_COL).value).strip()
            if supplier_site and vendor:
                result.setdefault(_supplier_site_key(supplier_site), vendor)
        return result
    finally:
        wb.close()


def assign_open_po_vendors(
    open_po: Sequence[OpenPoRecord],
    parts_by_part: Mapping[str, CtbPart],
    vendor_by_supplier_site: Mapping[str, str] | None = None,
) -> None:
    site_map = vendor_by_supplier_site or {}
    for record in open_po:
        if record.vendor.strip():
            continue
        vendor = _fallback_vendor_from_part(parts_by_part.get(record.item))
        if not vendor:
            vendor = site_map.get(_supplier_site_key(record.supplier_site), "")
        record.vendor = vendor


def _eta_report_vendor(part: CtbPart, records: Sequence[OpenPoRecord]) -> str:
    for record in records:
        if record.vendor.strip():
            return record.vendor.strip()
    return _fallback_vendor_from_part(part)


def build_part_map(
    periods: Sequence[Period],
    bom_rows: Sequence[BomRow],
    shortage: dict[str, ShortageRecord],
    open_po: Sequence[OpenPoRecord],
) -> tuple[dict[str, CtbPart], list[str]]:
    parts: dict[str, CtbPart] = {}
    order = []

    def get_part(part: str) -> CtbPart:
        if part not in parts:
            parts[part] = CtbPart(part=part, demand=[0.0] * len(periods))
            order.append(part)
        return parts[part]

    for row in bom_rows:
        part = get_part(row.child)
        part.bom_rows.append(row)
        for idx, value in enumerate(row.demand):
            part.demand[idx] += value

    for record in open_po:
        part = get_part(record.item)
        part.open_po.append(record)

    for part_no, record in shortage.items():
        part = get_part(part_no)
        part.shortage = record
        if not part.category:
            part.category = record.description

    for part in parts.values():
        if part.bom_rows:
            part.model = _model_from_bom_rows(part.bom_rows)
            part.vendor = _vendor_from_bom_rows(part.bom_rows)

    return parts, order


def filter_ctb_parts(parts: dict[str, CtbPart], order: Sequence[str]) -> list[CtbPart]:
    return [
        parts[part]
        for part in order
        if any(parts[part].demand)
        or parts[part].open_po
        or (
            parts[part].shortage is not None
            and (
                parts[part].shortage.over_shortage
                or parts[part].shortage.po_remain
                or parts[part].shortage.hld
                or parts[part].shortage.bor_mm
            )
        )
    ]


def build_parts(
    periods: Sequence[Period],
    bom_rows: Sequence[BomRow],
    shortage: dict[str, ShortageRecord],
    open_po: Sequence[OpenPoRecord],
) -> list[CtbPart]:
    parts, order = build_part_map(periods, bom_rows, shortage, open_po)
    return filter_ctb_parts(parts, order)


def build_eta_report_rows(
    periods: Sequence[Period],
    parts: Sequence[CtbPart],
    *,
    demand_by_part: Mapping[str, Sequence[float]] | None = None,
    initial_sum_cols: tuple[int, int] | None = None,
    period_start_col: int = CTB_FIRST_PERIOD_COL,
    default_eta_lead_days: int = ETA_LEAD_DAYS,
    eta_lead_days_by_supplier_site: Mapping[str, int] | None = None,
) -> list[EtaReportRow]:
    rows: list[EtaReportRow] = []
    for part in parts:
        if not part.open_po:
            continue
        demand = (
            demand_by_part.get(part.part, part.demand)
            if demand_by_part is not None
            else part.demand
        )
        schedules = eta_schedule_for_records(
            periods,
            part.open_po,
            demand=demand,
            over_shortage=part.shortage.over_shortage if part.shortage else 0.0,
            initial_sum_cols=initial_sum_cols,
            period_start_col=period_start_col,
            default_lead_days=default_eta_lead_days,
            lead_days_by_supplier_site=eta_lead_days_by_supplier_site,
        )
        records_by_key: dict[str, list[OpenPoRecord]] = defaultdict(list)
        for record in part.open_po:
            records_by_key[record.key].append(record)
        for key, records in records_by_key.items():
            schedule = schedules.get(key, [0.0] * len(periods))
            po_remain = sum(record.quantity_due for record in records)
            if not po_remain and not any(schedule):
                continue
            rows.append(
                EtaReportRow(
                    model=part.model,
                    part_no=part.part,
                    po_remain=po_remain,
                    vendor=_eta_report_vendor(part, records),
                    eta=schedule,
                )
            )
    return rows


def write_auxiliary_sheets(
    wb: Workbook,
    periods: Sequence[Period],
    bom_rows: Sequence[BomRow],
    shortage_records: dict[str, ShortageRecord],
    open_po_records: Sequence[OpenPoRecord],
) -> None:
    ws = wb.create_sheet(CTB_BOM_SHEET)
    headers = ["Model", "Parent P/N", "Child P/N", "USE", "Remark", "vendor"]
    for col, value in enumerate(headers, start=1):
        write_text_cell(ws.cell(1, col), value)
    for offset, period in enumerate(periods, start=len(headers) + 1):
        write_text_cell(ws.cell(1, offset), period.header4 or period.label)
    total_col = len(headers) + len(periods) + 1
    write_text_cell(ws.cell(1, total_col), "total")
    for row_idx, row in enumerate(bom_rows, start=2):
        values = [row.category, row.parent, row.child, row.use, row.remark, row.vendor]
        for col, value in enumerate(values, start=1):
            if col == 4:
                write_number_cell(ws.cell(row_idx, col), value)
            else:
                write_text_cell(ws.cell(row_idx, col), value)
        for offset, value in enumerate(row.demand, start=len(headers) + 1):
            write_number_cell(ws.cell(row_idx, offset), clean_number(value))
        write_number_cell(ws.cell(row_idx, total_col), clean_number(sum(row.demand)))
    autosize(ws, maximum=22)

    ws = wb.create_sheet(CTB_OVER_SHORTAGE_SHEET)
    headers = [
        "Part No", "Description", "Buyer", "Planner", "Lead Time",
        "Po Remain", "Over Shortage", "HLD", "BOR MM", "Overshortage1",
    ]
    for col, value in enumerate(headers, start=1):
        write_text_cell(ws.cell(1, col), value)
    for row_idx, record in enumerate(shortage_records.values(), start=2):
        values = [
            record.part, record.description, record.buyer, record.planner, record.lead_time,
            record.po_remain, record.over_shortage, record.hld, record.bor_mm,
            record.overshortage1,
        ]
        for col, value in enumerate(values, start=1):
            if col in {6, 7, 8, 9, 10}:
                write_number_cell(ws.cell(row_idx, col), clean_number(numeric(value)))
            else:
                write_text_cell(ws.cell(row_idx, col), value)
    if shortage_records:
        _add_negative_font_rule(ws, f"G2:G{len(shortage_records) + 1}")
    autosize(ws, maximum=24)

    ws = wb.create_sheet(CTB_OPEN_PO_SHEET)
    headers = ["key", "Item", "Supplier", "Supplier Site", "Quantity Due", "Need By Date", "Vendor"]
    for col, value in enumerate(headers, start=1):
        write_text_cell(ws.cell(1, col), value)
    for row_idx, record in enumerate(open_po_records, start=2):
        values = [
            record.key,
            record.item,
            record.supplier,
            record.supplier_site,
            record.quantity_due,
            record.need_by_date.isoformat() if record.need_by_date else "",
            record.vendor,
        ]
        for col, value in enumerate(values, start=1):
            if col == 5:
                write_number_cell(ws.cell(row_idx, col), clean_number(numeric(value)))
            else:
                write_text_cell(ws.cell(row_idx, col), value)
    autosize(ws, maximum=28)


def copy_dps_pp_sheet(wb: Workbook, dps_pp_path: Path) -> None:
    source_wb = load_workbook(dps_pp_path, data_only=True)
    try:
        source_name = _sheet_name(source_wb, CTB_DPS_PP_SHEET)
        if source_name is None:
            return
        source_ws = source_wb[source_name]
        ws = wb.create_sheet(CTB_DPS_PP_SHEET)
        for row in source_ws.iter_rows():
            for cell in row:
                target = ws.cell(cell.row, cell.column)
                if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                    write_number_cell(target, cell.value)
                else:
                    write_text_cell(target, cell.value)
        autosize(ws, maximum=18)
    finally:
        source_wb.close()


def _write_formula_cell(cell, formula: str) -> None:
    cell.value = formula
    cell.number_format = "General"


def _cell_ref(row_idx: int, col_idx: int, *, absolute_col: bool = False) -> str:
    col = get_column_letter(col_idx)
    return f"{'$' if absolute_col else ''}{col}{row_idx}"


def _sheet_ref(sheet_name: str) -> str:
    return "'" + sheet_name.replace("'", "''") + "'"


def _row_range_ref(row_idx: int, start_col: int, end_col: int) -> str:
    if start_col > end_col:
        return ""
    start_ref = _cell_ref(row_idx, start_col)
    end_ref = _cell_ref(row_idx, end_col)
    return start_ref if start_col == end_col else f"{start_ref}:{end_ref}"


def _period_row_range_ref(
    row_idx: int,
    period_columns: Sequence[tuple[int, Period]],
    col_range: tuple[int, int] | None = None,
) -> str:
    cols = [
        col
        for col, _period in period_columns
        if col_range is None or col_range[0] <= col <= col_range[1]
    ]
    if not cols:
        return ""
    return _row_range_ref(row_idx, cols[0], cols[-1])


def _sum_expression(ref: str) -> str:
    return f"SUM({ref})" if ref else "0"


def _sum_period_formula(
    row_idx: int,
    period_columns: Sequence[tuple[int, Period]],
    col_range: tuple[int, int] | None = None,
) -> str:
    return f"={_sum_expression(_period_row_range_ref(row_idx, period_columns, col_range))}"


def _sum_rows_in_col_expression(row_indices: Sequence[int], col_idx: int) -> str:
    if not row_indices:
        return "0"
    sorted_rows = sorted(row_indices)
    if len(sorted_rows) == 1:
        return _cell_ref(sorted_rows[0], col_idx)
    if sorted_rows == list(range(sorted_rows[0], sorted_rows[-1] + 1)):
        return f"SUM({_cell_ref(sorted_rows[0], col_idx)}:{_cell_ref(sorted_rows[-1], col_idx)})"
    refs = ",".join(_cell_ref(row_idx, col_idx) for row_idx in sorted_rows)
    return f"SUM({refs})"


def _over_shortage_lookup_formula(row_idx: int) -> str:
    sheet = _sheet_ref(CTB_OVER_SHORTAGE_SHEET)
    return f"=SUMIF({sheet}!$A:$A,{_cell_ref(row_idx, 3, absolute_col=True)},{sheet}!$G:$G)"


def _open_po_lookup_formula(row_idx: int) -> str:
    sheet = _sheet_ref(CTB_OPEN_PO_SHEET)
    return f"=SUMIF({sheet}!$A:$A,{_cell_ref(row_idx, 4, absolute_col=True)},{sheet}!$E:$E)"


def _first_balance_formula(
    balance_row: int,
    demand_row: int,
    period_columns: Sequence[tuple[int, Period]],
    initial_sum_cols: tuple[int, int] | None = None,
    over_shortage_col: int = CTB_OVER_SHORTAGE_COL,
) -> str:
    if initial_sum_cols is None:
        demand_ref = _period_row_range_ref(demand_row, period_columns[1:])
    else:
        demand_ref = _period_row_range_ref(demand_row, period_columns, initial_sum_cols)
    demand_expr = _sum_expression(demand_ref)
    return f"={_cell_ref(balance_row, over_shortage_col)}+{demand_expr}"


def _next_balance_formula(
    balance_row: int,
    demand_row: int,
    eta_rows: Sequence[int],
    other_rows: Sequence[int],
    prev_col: int,
    current_col: int,
) -> str:
    eta_expr = _sum_rows_in_col_expression(eta_rows, prev_col)
    other_expr = _sum_rows_in_col_expression(other_rows, current_col)
    return (
        f"={_cell_ref(balance_row, prev_col)}"
        f"+{eta_expr}"
        f"-{_cell_ref(demand_row, current_col)}"
        f"-{other_expr}"
    )


def _write_balance_formulas(
    ws,
    balance_row: int,
    demand_row: int,
    eta_rows: Sequence[int],
    other_rows: Sequence[int],
    period_columns: Sequence[tuple[int, Period]],
    initial_sum_cols: tuple[int, int] | None = None,
    over_shortage_col: int = CTB_OVER_SHORTAGE_COL,
) -> None:
    for idx, (col, _period) in enumerate(period_columns):
        if idx == 0:
            formula = _first_balance_formula(
                balance_row,
                demand_row,
                period_columns,
                initial_sum_cols,
                over_shortage_col,
            )
        else:
            formula = _next_balance_formula(
                balance_row,
                demand_row,
                eta_rows,
                other_rows,
                period_columns[idx - 1][0],
                col,
            )
        _write_formula_cell(ws.cell(balance_row, col), formula)


def _po_remain_formula(
    balance_row: int,
    period_columns: Sequence[tuple[int, Period]],
    po_remain_period_idx: int | None,
    over_shortage_col: int = CTB_OVER_SHORTAGE_COL,
) -> str | None:
    if po_remain_period_idx is None or po_remain_period_idx >= len(period_columns):
        return None
    balance_col = period_columns[po_remain_period_idx][0]
    return (
        f"={_cell_ref(balance_row, over_shortage_col)}"
        f"-{_cell_ref(balance_row, balance_col)}"
    )


def _negative_font_rule() -> CellIsRule:
    return CellIsRule(operator="lessThan", formula=["0"], font=Font(color=NEGATIVE_FONT_COLOR))


def _add_negative_font_rule(ws, cell_range: str) -> None:
    if cell_range:
        ws.conditional_formatting.add(cell_range, _negative_font_rule())


def _apply_ctb_negative_formatting(
    ws,
    balance_rows: Sequence[int],
    period_columns: Sequence[tuple[int, Period]],
    over_shortage_col: int = CTB_OVER_SHORTAGE_COL,
) -> None:
    for row_idx in balance_rows:
        _add_negative_font_rule(ws, f"{_cell_ref(row_idx, over_shortage_col)}")
        if period_columns:
            _add_negative_font_rule(
                ws,
                _row_range_ref(row_idx, period_columns[0][0], period_columns[-1][0]),
            )


def _enable_formula_recalculation(wb: Workbook) -> None:
    calc = getattr(wb, "calculation", None)
    if calc is None:
        return
    calc.calcMode = "auto"
    calc.fullCalcOnLoad = True
    calc.forceFullCalc = True


def _save_ctb_workbook_checked(wb: Workbook, output_path: Path) -> None:
    """Atomically save a CTB workbook and verify it can be reopened.

    Writing to a temporary XLSX first prevents a failed save from leaving a
    truncated file at the public output path.  The reopen check catches the
    most common package/XML failures before the runner reports success.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = output_path.with_name(
        f".{output_path.stem}.tmp{output_path.suffix}"
    )
    try:
        if temporary_path.exists():
            temporary_path.unlink()
        wb.save(temporary_path)
        with zipfile.ZipFile(temporary_path) as archive:
            broken_member = archive.testzip()
            if broken_member is not None:
                raise OSError(f"輸出 XLSX 封裝校驗失敗：{broken_member}")
        check_wb = load_workbook(
            temporary_path,
            read_only=True,
            data_only=False,
            keep_links=False,
        )
        try:
            tuple(check_wb.sheetnames)
        finally:
            check_wb.close()
        os.replace(temporary_path, output_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def _ctb_sheet_part(source_zip: zipfile.ZipFile, sheet_name: str) -> str:
    """Return the XLSX package part for a worksheet name."""
    workbook_root = ET.fromstring(source_zip.read("xl/workbook.xml"))
    rels_root = ET.fromstring(source_zip.read("xl/_rels/workbook.xml.rels"))
    sheet_node = next(
        (
            node
            for node in workbook_root.iter()
            if _xml_local_name(node.tag) == "sheet"
            and node.attrib.get("name") == sheet_name
        ),
        None,
    )
    if sheet_node is None:
        raise SystemExit(f"XLSX 找不到 CTB 工作表：{sheet_name}")
    rel_id = sheet_node.attrib.get(f"{{{_OOXML_REL_NS}}}id")
    relationship = next(
        (node for node in rels_root if node.attrib.get("Id") == rel_id),
        None,
    )
    if relationship is None:
        raise SystemExit(f"XLSX 找不到 CTB 工作表的 relationship：{sheet_name}")
    return _workbook_rel_target_part(relationship.attrib.get("Target", ""))


def _set_workbook_recalculation(workbook_bytes: bytes) -> bytes:
    """Set recalculation flags without rebuilding the workbook XML.

    ``workbook.xml`` can contain Excel markup-compatibility content such as
    ``mc:AlternateContent``.  Re-serializing it with ``ElementTree`` changes
    namespace prefixes and can leave prefixes referenced by ``mc:Ignorable``
    or ``Requires`` undeclared.  Excel rejects that package even though
    openpyxl and LibreOffice may still read it.  Patch only the ``calcPr``
    element so every original byte outside the requested attributes remains
    untouched.
    """
    calc_match = re.search(
        rb"<calcPr\b[^>]*(?:/>|>.*?</calcPr>)",
        workbook_bytes,
        flags=re.DOTALL,
    )
    attributes = {
        b"calcMode": b"auto",
        b"fullCalcOnLoad": b"1",
        b"forceFullCalc": b"1",
    }
    if calc_match is None:
        closing_tag = b"</workbook>"
        closing_index = workbook_bytes.rfind(closing_tag)
        if closing_index < 0:
            raise SystemExit("XLSX workbook.xml 找不到結尾標籤")
        calc_xml = b'<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/>'
        return (
            workbook_bytes[:closing_index]
            + calc_xml
            + workbook_bytes[closing_index:]
        )

    calc_xml = calc_match.group(0)
    for name, value in attributes.items():
        attr_pattern = re.compile(
            rb"(\s+)" + re.escape(name) + rb"=(['\"])(.*?)\2"
        )
        replacement = rb"\g<1>" + name + rb"=\g<2>" + value + rb"\g<2>"
        if attr_pattern.search(calc_xml):
            calc_xml = attr_pattern.sub(replacement, calc_xml, count=1)
            continue

        close = b"/>" if calc_xml.rstrip().endswith(b"/>") else b">"
        close_index = calc_xml.rfind(close)
        if close_index < 0:
            raise SystemExit("XLSX workbook.xml 的 calcPr 標籤格式錯誤")
        calc_xml = (
            calc_xml[:close_index]
            + b" "
            + name
            + b'="'
            + value
            + b'"'
            + calc_xml[close_index:]
        )

    return (
        workbook_bytes[:calc_match.start()]
        + calc_xml
        + workbook_bytes[calc_match.end():]
    )


_XML_ROW_RE = re.compile(
    rb"<row\b[^>]*\br=(['\"])(?P<row>\d+)\1[^>]*>(?P<body>.*?)</row>",
    flags=re.DOTALL,
)
_XML_CELL_RE = re.compile(
    rb"<c\b[^<>]*?\br=(['\"])(?P<ref>[A-Z]+\d+)\1[^<>]*?(?:/>|>.*?</c>)",
    flags=re.DOTALL,
)
_XML_VALUE_RE = re.compile(
    rb"<v\b[^>]*(?:/>|>.*?</v>)",
    flags=re.DOTALL,
)
_XML_CELL_TYPE_RE = re.compile(rb"\s+t=(['\"])[^'\"]*\1")


def _xml_cell_match(body: bytes, cell_ref: str) -> re.Match[bytes] | None:
    target = cell_ref.upper().encode("ascii")
    return next(
        (
            match
            for match in _XML_CELL_RE.finditer(body)
            if match.group("ref").upper() == target
        ),
        None,
    )


def _xml_cell_column(cell_ref: str) -> int:
    match = re.match(r"([A-Z]+)", cell_ref.upper())
    if match is None:
        raise SystemExit(f"XLSX 儲存格位置無效：{cell_ref}")
    return column_index_from_string(match.group(1))


def _xml_cell_opening(cell_xml: bytes) -> tuple[bytes, bytes]:
    opening_end = cell_xml.find(b">")
    if opening_end < 0:
        raise SystemExit("XLSX worksheet 儲存格標籤格式錯誤")
    opening = cell_xml[: opening_end + 1]
    if opening.rstrip().endswith(b"/>"):
        opening = opening.rstrip()[:-2] + b">"
        closing = b"</c>"
    else:
        closing = b"</c>"
    return _XML_CELL_TYPE_RE.sub(b"", opening, count=1), closing


def _replace_xml_cell_value(
    body: bytes,
    cell_match: re.Match[bytes],
    value: float | None,
) -> bytes:
    cell_xml = cell_match.group(0)
    opening, closing = _xml_cell_opening(cell_xml)
    value_xml = b"" if value is None else (
        b"<v>" + str(clean_number(float(value))).encode("ascii") + b"</v>"
    )
    replacement = opening + value_xml + closing
    return body[: cell_match.start()] + replacement + body[cell_match.end() :]


def _replace_xml_formula_cache(
    body: bytes,
    cell_match: re.Match[bytes],
    value: float | None,
) -> bytes:
    cell_xml = cell_match.group(0)
    opening, closing = _xml_cell_opening(cell_xml)
    if cell_xml.rstrip().endswith(b"/>"):
        inner = b""
    else:
        opening_end = cell_xml.find(b">")
        inner = cell_xml[opening_end + 1 : -len(b"</c>")]
    value_matches = list(_XML_VALUE_RE.finditer(inner))
    value_xml = b"" if value is None else (
        b"<v>" + str(clean_number(float(value))).encode("ascii") + b"</v>"
    )
    if value_matches:
        first_start = value_matches[0].start()
        for value_match in reversed(value_matches):
            inner = inner[: value_match.start()] + inner[value_match.end() :]
        if value_xml:
            inner = inner[:first_start] + value_xml + inner[first_start:]
    elif value_xml:
        inner += value_xml
    replacement = opening + inner + closing
    return body[: cell_match.start()] + replacement + body[cell_match.end() :]


def _insert_xml_cell(
    body: bytes,
    cell_ref: str,
    value: float | None,
) -> bytes:
    value_xml = b"" if value is None else (
        b"<v>" + str(clean_number(float(value))).encode("ascii") + b"</v>"
    )
    new_cell = (
        b'<c r="'
        + cell_ref.encode("ascii")
        + b'">'
        + value_xml
        + b"</c>"
    )
    target_column = _xml_cell_column(cell_ref)
    for cell_match in _XML_CELL_RE.finditer(body):
        existing_ref = cell_match.group("ref").decode("ascii")
        if _xml_cell_column(existing_ref) > target_column:
            return body[: cell_match.start()] + new_cell + body[cell_match.start() :]
    return body + new_cell


def _patch_xml_row(
    body: bytes,
    updates: Mapping[tuple[int, int], float | None],
    cached_values: Mapping[tuple[int, int], float | None],
    row_number: int,
) -> bytes:
    for (_row, column_number), value in sorted(updates.items()):
        cell_ref = _cell_ref(row_number, column_number)
        cell_match = _xml_cell_match(body, cell_ref)
        if cell_match is None:
            body = _insert_xml_cell(body, cell_ref, value)
        else:
            body = _replace_xml_cell_value(body, cell_match, value)

    for (_row, column_number), value in sorted(cached_values.items()):
        cell_ref = _cell_ref(row_number, column_number)
        cell_match = _xml_cell_match(body, cell_ref)
        if cell_match is None:
            raise SystemExit(f"CTB 工作表找不到公式儲存格：{cell_ref}")
        body = _replace_xml_formula_cache(body, cell_match, value)
    return body


def _patch_ctb_eta_sheet_xml(
    sheet_bytes: bytes,
    updates: Mapping[tuple[int, int], float | None],
    cached_values: Mapping[tuple[int, int], float | None] | None = None,
) -> bytes:
    """Patch ETA cells and formula caches without re-serializing the sheet.

    ETA cells are replaced completely because they are the values generated by
    the scheduler.  Formula cells keep their ``<f>`` node; only their cached
    ``<v>`` result is refreshed.  This lets Excel display the new Balance
    immediately while the original worksheet XML, prefixes, and extensions
    remain intact.
    """
    grouped_updates: dict[int, dict[tuple[int, int], float | None]] = defaultdict(dict)
    for key, value in updates.items():
        grouped_updates[key[0]][key] = value
    grouped_cached: dict[int, dict[tuple[int, int], float | None]] = defaultdict(dict)
    for key, value in (cached_values or {}).items():
        grouped_cached[key[0]][key] = value

    row_matches = {
        int(match.group("row")): match
        for match in _XML_ROW_RE.finditer(sheet_bytes)
    }
    all_rows = set(grouped_updates) | set(grouped_cached)
    for row_number in all_rows:
        if row_number not in row_matches:
            raise SystemExit(f"CTB 工作表找不到 ETA 列：第 {row_number} 列")

    # Work backwards so replacing one row body never invalidates the offsets
    # of rows that still need to be patched.
    for row_number in sorted(all_rows, reverse=True):
        row_match = row_matches[row_number]
        body = row_match.group("body")
        patched_body = _patch_xml_row(
            body,
            grouped_updates[row_number],
            grouped_cached[row_number],
            row_number,
        )
        sheet_bytes = (
            sheet_bytes[: row_match.start("body")]
            + patched_body
            + sheet_bytes[row_match.end("body") :]
        )
    return sheet_bytes


_XML_CELL_FORMULA_RE = re.compile(
    rb"<f\b[^>]*>(?P<body>.*?)</f>",
    flags=re.DOTALL,
)
_XML_RELATIONSHIP_RE = re.compile(
    rb"<Relationship\b[^>]*/>",
    flags=re.DOTALL,
)
_XML_CONTENT_TYPE_OVERRIDE_RE = re.compile(
    rb"<Override\b[^>]*/>",
    flags=re.DOTALL,
)


def _rewrite_ctb_formula_text(
    formula: str,
    sheet_names: set[str],
    sheet_name_map: Mapping[str, str],
) -> tuple[str, bool]:
    """Rewrite embedded workbook references and report unresolved links."""
    unresolved = False

    def replace_external(match: re.Match[str]) -> str:
        nonlocal unresolved
        external_sheet = match.group(2)
        if external_sheet in sheet_names:
            return f"'{external_sheet}'!"
        unresolved = True
        return match.group(0)

    updated = re.sub(r"\[([^\]]+)\]([^!]+)!", replace_external, formula)
    for old_name, new_name in sheet_name_map.items():
        updated = updated.replace(f"'{old_name}'!", f"'{new_name}'!")
        updated = updated.replace(f"{old_name}!", f"{new_name}!")
    return updated, unresolved


def _patch_ctb_worksheet_formula_references(
    sheet_bytes: bytes,
    sheet_names: set[str],
    sheet_name_map: Mapping[str, str],
) -> bytes:
    """Patch formula references without reserializing worksheet XML."""

    def replace_cell(cell_match: re.Match[bytes]) -> bytes:
        cell_xml = cell_match.group(0)
        formula_matches = list(_XML_CELL_FORMULA_RE.finditer(cell_xml))
        if not formula_matches:
            return cell_xml

        patched = cell_xml
        for formula_match in reversed(formula_matches):
            formula = html_unescape(
                formula_match.group("body").decode("utf-8", errors="replace")
            )
            updated, unresolved = _rewrite_ctb_formula_text(
                formula,
                sheet_names,
                sheet_name_map,
            )
            if unresolved:
                opening, closing = _xml_cell_opening(cell_xml)
                return opening + closing
            if updated == formula:
                continue
            escaped = html_escape(updated, quote=False).encode("utf-8")
            replacement = (
                formula_match.group(0)[: formula_match.start("body") - formula_match.start()]
                + escaped
                + formula_match.group(0)[formula_match.end("body") - formula_match.start() :]
            )
            patched = (
                patched[: formula_match.start()]
                + replacement
                + patched[formula_match.end() :]
            )
        return patched

    return _XML_CELL_RE.sub(replace_cell, sheet_bytes)


def _patch_ctb_sheet_name(
    workbook_bytes: bytes,
    sheet_name_map: Mapping[str, str],
) -> bytes:
    for old_name, new_name in sheet_name_map.items():
        old_bytes = old_name.encode("utf-8")
        new_bytes = new_name.encode("utf-8")
        pattern = re.compile(
            rb"(<sheet\b[^>]*\bname=)(['\"])"
            + re.escape(old_bytes)
            + rb"\2"
        )
        workbook_bytes = pattern.sub(
            lambda match: match.group(1) + match.group(2) + new_bytes + match.group(2),
            workbook_bytes,
        )
        # Defined names such as _xlnm._FilterDatabase also contain a sheet
        # reference.  openpyxl updates these while saving; keep the same
        # behavior when the package is patched in place.
        workbook_bytes = workbook_bytes.replace(
            b"'" + old_bytes + b"'!",
            b"'" + new_bytes + b"'!",
        )
        workbook_bytes = workbook_bytes.replace(
            old_bytes + b"!",
            new_bytes + b"!",
        )
    return workbook_bytes


def _patch_ctb_worksheet_visibility(sheet_bytes: bytes) -> bytes:
    """Apply the generated-workbook visible-column/no-freeze-pane policy."""

    def patch_column(match: re.Match[bytes]) -> bytes:
        tag = match.group(0)
        tag = re.sub(
            rb"\s+(?:hidden|collapsed)=(['\"])(?:1|true)\1",
            b"",
            tag,
            flags=re.IGNORECASE,
        )
        return tag

    sheet_bytes = re.sub(
        rb"<col\b[^>]*(?:/>|>.*?</col>)",
        patch_column,
        sheet_bytes,
        flags=re.DOTALL,
    )
    return re.sub(
        rb"<pane\b[^>]*/>|<pane\b[^>]*>.*?</pane>",
        b"",
        sheet_bytes,
        flags=re.DOTALL,
    )


def _styles_dxf_count(styles_bytes: bytes) -> int:
    match = re.search(rb"<dxfs\b[^>]*\bcount=['\"](\d+)['\"]", styles_bytes)
    return int(match.group(1)) if match else 0


def _append_ctb_negative_dxf(styles_bytes: bytes) -> tuple[bytes, int]:
    """Add the red-negative differential style and return its dxfId."""
    dxf_id = _styles_dxf_count(styles_bytes)
    red_dxf = b'<dxf><font><color rgb="FFFF0000"/></font></dxf>'
    dxfs_match = re.search(
        rb"<dxfs\b(?P<attrs>[^>]*)>(?P<body>.*?)</dxfs>",
        styles_bytes,
        flags=re.DOTALL,
    )
    if dxfs_match is not None:
        attrs = dxfs_match.group("attrs")
        if re.search(rb"\bcount=['\"]\d+['\"]", attrs):
            attrs = re.sub(
                rb"(\bcount=['\"])(\d+)(['\"])",
                lambda match: match.group(1)
                + str(dxf_id + 1).encode("ascii")
                + match.group(3),
                attrs,
                count=1,
            )
        else:
            attrs += b' count="' + str(dxf_id + 1).encode("ascii") + b'"'
        replacement = (
            b"<dxfs"
            + attrs
            + b">"
            + dxfs_match.group("body")
            + red_dxf
            + b"</dxfs>"
        )
        return (
            styles_bytes[: dxfs_match.start()]
            + replacement
            + styles_bytes[dxfs_match.end() :],
            dxf_id,
        )

    marker = b"</styleSheet>"
    marker_index = styles_bytes.rfind(marker)
    if marker_index < 0:
        raise SystemExit("XLSX styles.xml 找不到 styleSheet 結尾")
    dxfs = b'<dxfs count="1">' + red_dxf + b"</dxfs>"
    return (
        styles_bytes[:marker_index]
        + dxfs
        + styles_bytes[marker_index:],
        0,
    )


def _append_ctb_negative_formatting(
    sheet_bytes: bytes,
    balance_rows: Sequence[int],
    period_columns: Sequence[tuple[int, Period]],
    dxf_id: int,
) -> bytes:
    if not balance_rows:
        return sheet_bytes

    priority_matches = re.findall(
        rb"<cfRule\b[^>]*\bpriority=['\"](\d+)['\"]",
        sheet_bytes,
    )
    next_priority = max((int(value) for value in priority_matches), default=0) + 1
    rules: list[bytes] = []
    for row_idx in balance_rows:
        ranges = [_cell_ref(row_idx, AVTC_TEMPLATE_OVER_SHORTAGE_COL)]
        if period_columns:
            ranges.append(
                _row_range_ref(
                    row_idx,
                    period_columns[0][0],
                    period_columns[-1][0],
                )
            )
        for cell_range in ranges:
            rules.append(
                (
                    f'<conditionalFormatting sqref="{cell_range}">'
                    f'<cfRule type="cellIs" priority="{next_priority}" '
                    f'operator="lessThan" dxfId="{dxf_id}">'
                    "<formula>0</formula></cfRule></conditionalFormatting>"
                ).encode("ascii")
            )
            next_priority += 1

    insertion = b"".join(rules)
    marker = b"<pageMargins"
    marker_index = sheet_bytes.find(marker)
    if marker_index < 0:
        marker = b"</worksheet>"
        marker_index = sheet_bytes.rfind(marker)
    if marker_index < 0:
        raise SystemExit("XLSX CTB 工作表找不到 conditionalFormatting 插入位置")
    return sheet_bytes[:marker_index] + insertion + sheet_bytes[marker_index:]


def _remove_ctb_external_link_relationships(
    rels_bytes: bytes,
) -> tuple[bytes, set[str]]:
    dropped_parts: set[str] = set()

    def replace_relationship(match: re.Match[bytes]) -> bytes:
        tag = match.group(0)
        if b"externalLink" not in tag:
            return tag
        target_match = re.search(rb"\bTarget=['\"]([^'\"]+)['\"]", tag)
        if target_match is not None:
            dropped_parts.add(
                _workbook_rel_target_part(
                    target_match.group(1).decode("utf-8", errors="replace")
                )
            )
        return b""

    return _XML_RELATIONSHIP_RE.sub(replace_relationship, rels_bytes), dropped_parts


def _remove_ctb_external_link_content_types(
    content_types_bytes: bytes,
    dropped_parts: set[str],
) -> bytes:
    def replace_override(match: re.Match[bytes]) -> bytes:
        tag = match.group(0)
        part_match = re.search(rb"\bPartName=['\"]/([^'\"]+)['\"]", tag)
        if part_match is None:
            return tag
        return b"" if part_match.group(1).decode("utf-8") in dropped_parts else tag

    return _XML_CONTENT_TYPE_OVERRIDE_RE.sub(replace_override, content_types_bytes)


def _workbook_sheet_names(workbook_bytes: bytes) -> tuple[str, ...]:
    root = ET.fromstring(workbook_bytes)
    return tuple(
        node.attrib.get("name", "")
        for node in root.iter()
        if _xml_local_name(node.tag) == "sheet"
    )


def _save_fixed_ctb_with_patched_eta(
    source_path: Path,
    output_path: Path,
    source_sheet_name: str,
    updates: Mapping[tuple[int, int], float | None],
    balance_rows: Sequence[int],
    period_columns: Sequence[tuple[int, Period]],
) -> None:
    """Save fixed AVTC CTB by patching the package instead of loading all sheets."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = output_path.with_name(
        f".{output_path.stem}.tmp{output_path.suffix}"
    )
    try:
        if temporary_path.exists():
            temporary_path.unlink()
        with zipfile.ZipFile(source_path, "r") as source_zip:
            source_workbook = source_zip.read("xl/workbook.xml")
            sheet_names = set(_workbook_sheet_names(source_workbook))
            sheet_name_map = (
                {source_sheet_name: CTB_SHEET}
                if source_sheet_name != CTB_SHEET
                else {}
            )
            ctb_part = _ctb_sheet_part(source_zip, source_sheet_name)
            patched_workbook = _patch_ctb_sheet_name(
                source_workbook,
                sheet_name_map,
            )
            patched_workbook = re.sub(
                rb"<externalReferences\b[^>]*/>|<externalReferences\b[^>]*>.*?</externalReferences>",
                b"",
                patched_workbook,
                flags=re.DOTALL,
            )
            patched_workbook = _set_workbook_recalculation(patched_workbook)

            workbook_rels = source_zip.read("xl/_rels/workbook.xml.rels")
            patched_workbook_rels, dropped_parts = _remove_ctb_external_link_relationships(
                workbook_rels
            )
            for part_name in tuple(dropped_parts):
                part = Path(part_name)
                dropped_parts.add(
                    posixpath.join(
                        part.parent.as_posix(),
                        "_rels",
                        f"{part.name}.rels",
                    )
                )
            patched_content_types = _remove_ctb_external_link_content_types(
                source_zip.read("[Content_Types].xml"),
                dropped_parts,
            )
            patched_styles, dxf_id = _append_ctb_negative_dxf(
                source_zip.read("xl/styles.xml")
            )
            worksheet_parts = {
                info.filename
                for info in source_zip.infolist()
                if info.filename.startswith("xl/worksheets/")
                and info.filename.endswith(".xml")
            }

            with zipfile.ZipFile(temporary_path, "w") as output_zip:
                for info in source_zip.infolist():
                    if info.filename in dropped_parts:
                        continue
                    if info.filename == "xl/workbook.xml":
                        data = patched_workbook
                    elif info.filename == "xl/_rels/workbook.xml.rels":
                        data = patched_workbook_rels
                    elif info.filename == "[Content_Types].xml":
                        data = patched_content_types
                    elif info.filename == "xl/styles.xml":
                        data = patched_styles
                    elif info.filename in worksheet_parts:
                        data = _patch_ctb_worksheet_formula_references(
                            source_zip.read(info),
                            sheet_names,
                            sheet_name_map,
                        )
                        data = _patch_ctb_worksheet_visibility(data)
                        if info.filename == ctb_part:
                            data = _patch_ctb_eta_sheet_xml(data, updates)
                            data = _append_ctb_negative_formatting(
                                data,
                                balance_rows,
                                period_columns,
                                dxf_id,
                            )
                    else:
                        data = source_zip.read(info)
                    output_zip.writestr(info, data)

        with zipfile.ZipFile(temporary_path) as archive:
            broken_member = archive.testzip()
            if broken_member is not None:
                raise OSError(f"輸出 XLSX 封裝校驗失敗：{broken_member}")
        check_wb = load_workbook(
            temporary_path,
            read_only=True,
            data_only=False,
            keep_links=False,
        )
        try:
            public_sheet_name = sheet_name_map.get(source_sheet_name, source_sheet_name)
            if public_sheet_name not in check_wb.sheetnames:
                raise OSError(f"輸出 XLSX 找不到 CTB 工作表：{public_sheet_name}")
        finally:
            check_wb.close()
        os.replace(temporary_path, output_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def _save_flexible_ctb_with_patched_eta(
    source_path: Path,
    output_path: Path,
    updates_by_sheet: Mapping[str, Mapping[tuple[int, int], float | None]],
    cached_values_by_sheet: Mapping[
        str,
        Mapping[tuple[int, int], float | None],
    ] | None = None,
) -> None:
    """Copy the original XLSX and patch all selected CTB sheets.

    The flexible AVTC CTB input contains Excel-specific features that should
    not be reconstructed by openpyxl.  Keeping every original package member
    avoids changing drawings, comments, formatting, and other workbook parts.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = output_path.with_name(
        f".{output_path.stem}.tmp{output_path.suffix}"
    )
    try:
        if temporary_path.exists():
            temporary_path.unlink()
        with zipfile.ZipFile(source_path, "r") as source_zip:
            patched_sheets: dict[str, bytes] = {}
            for sheet_name, updates in updates_by_sheet.items():
                sheet_part = _ctb_sheet_part(source_zip, sheet_name)
                patched_sheets[sheet_part] = _patch_ctb_eta_sheet_xml(
                    source_zip.read(sheet_part),
                    updates,
                    (cached_values_by_sheet or {}).get(sheet_name),
                )
            patched_workbook = _set_workbook_recalculation(
                source_zip.read("xl/workbook.xml")
            )
            with zipfile.ZipFile(temporary_path, "w") as output_zip:
                for info in source_zip.infolist():
                    if info.filename in patched_sheets:
                        data = patched_sheets[info.filename]
                    elif info.filename == "xl/workbook.xml":
                        data = patched_workbook
                    else:
                        data = source_zip.read(info)
                    output_zip.writestr(info, data)

        with zipfile.ZipFile(temporary_path) as archive:
            broken_member = archive.testzip()
            if broken_member is not None:
                raise OSError(f"輸出 XLSX 封裝校驗失敗：{broken_member}")
        check_wb = load_workbook(
            temporary_path,
            read_only=True,
            data_only=False,
            keep_links=False,
        )
        try:
            missing_sheets = [
                sheet_name
                for sheet_name in updates_by_sheet
                if sheet_name not in check_wb.sheetnames
            ]
            if missing_sheets:
                raise OSError(
                    "輸出 XLSX 找不到 CTB 工作表："
                    + ", ".join(missing_sheets)
                )
        finally:
            check_wb.close()
        os.replace(temporary_path, output_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def _write_header(ws, periods: Sequence[Period]) -> int:
    static_headers = [
        "Category", "model", "Part No", "", "Code", "",
        "Vendor", "", "Rate", "OVER SHORTAGE", "PO Remain", "total", "ETA目标",
    ]
    for col, value in enumerate(static_headers, start=1):
        write_text_cell(ws.cell(4, col), value)
    start_col = len(static_headers) + 1
    for offset, period in enumerate(periods, start=start_col):
        forecast_label = _forecast_period_label(period)
        if forecast_label:
            write_text_cell(ws.cell(1, offset), _month_label(period.start, period.header1))
            write_text_cell(ws.cell(2, offset), forecast_label)
            _clear_cell(ws.cell(3, offset))
            header4 = period.start.isoformat() if period.start else period.header4 or period.label
            write_text_cell(ws.cell(4, offset), header4)
        elif period.start is not None:
            write_text_cell(ws.cell(1, offset), _month_label(period.start, period.header1))
            write_text_cell(ws.cell(2, offset), week_label_for_date(period.start))
            write_text_cell(ws.cell(3, offset), period.start.strftime("%a"))
            write_text_cell(ws.cell(4, offset), period.start.isoformat())
        else:
            write_text_cell(ws.cell(1, offset), period.header1)
            write_text_cell(ws.cell(2, offset), period.header2)
            write_text_cell(ws.cell(3, offset), period.header3)
            write_text_cell(ws.cell(4, offset), period.header4 or period.label)
    return start_col


def _write_generated_summary_headers(ws, first_col: int) -> int:
    write_text_cell(ws.cell(4, first_col), "demand")
    write_text_cell(ws.cell(4, first_col + 1), "PO")
    _clear_cell(ws.cell(4, first_col + 2))
    return first_col + 2


def _write_optional_text_cell(cell, value) -> None:
    text = _cell_text(value)
    if text:
        write_text_cell(cell, text)
    else:
        _clear_cell(cell)


def _write_static_cells(
    ws,
    row_idx: int,
    part: CtbPart,
    row_type: str,
    key: str = "",
    po: OpenPoRecord | None = None,
    *,
    source_lookup_formulas: bool = True,
    preserve_columns: frozenset[int] = frozenset(),
) -> None:
    shortage = part.shortage
    supplier_site = po.supplier_site if po else ""
    key_value = _eta_key(part.part, supplier_site) if row_type.casefold() == "eta" and po is not None else key

    if 1 not in preserve_columns:
        _clear_cell(ws.cell(row_idx, 1))
    _write_optional_text_cell(ws.cell(row_idx, 2), part.model)
    write_text_cell(ws.cell(row_idx, 3), part.part)
    if row_type.casefold() == "eta" and po is not None:
        _write_formula_cell(ws.cell(row_idx, 4), f"={_cell_ref(row_idx, 3)}&{_cell_ref(row_idx, 5)}")
    else:
        _write_optional_text_cell(ws.cell(row_idx, 4), key_value)
    _write_optional_text_cell(ws.cell(row_idx, 5), supplier_site)
    if 6 not in preserve_columns:
        _write_optional_text_cell(ws.cell(row_idx, 6), part.vendor)
    if 7 not in preserve_columns:
        if row_type.casefold() == "eta":
            vendor = po.vendor if po and po.vendor else _fallback_vendor_from_part(part)
            _write_optional_text_cell(ws.cell(row_idx, 7), vendor)
        else:
            _clear_cell(ws.cell(row_idx, 7))
    _clear_cell(ws.cell(row_idx, 8))
    _clear_cell(ws.cell(row_idx, 9))
    if shortage and row_type.lower().startswith("balance"):
        if source_lookup_formulas:
            _write_formula_cell(ws.cell(row_idx, CTB_OVER_SHORTAGE_COL), _over_shortage_lookup_formula(row_idx))
        else:
            write_number_cell(
                ws.cell(row_idx, CTB_OVER_SHORTAGE_COL),
                clean_number(shortage.over_shortage),
            )
    else:
        _clear_cell(ws.cell(row_idx, CTB_OVER_SHORTAGE_COL))
    _clear_cell(ws.cell(row_idx, CTB_PO_REMAIN_COL))
    _clear_cell(ws.cell(row_idx, CTB_TOTAL_COL))
    write_text_cell(ws.cell(row_idx, 13), row_type)


def write_ctb_sheet(
    wb: Workbook,
    periods: Sequence[Period],
    parts: Sequence[CtbPart],
    *,
    dps_cutoff_end: dt.date | None = None,
    default_eta_lead_days: int = ETA_LEAD_DAYS,
    eta_lead_days_by_supplier_site: Mapping[str, int] | None = None,
    source_lookup_formulas: bool = True,
) -> dict:
    ws = wb.active
    ws.title = CTB_SHEET
    start_col = _write_header(ws, periods)
    last_period_col = start_col + len(periods) - 1
    end_col = _write_generated_summary_headers(ws, last_period_col + 1)
    summary_demand_col = last_period_col + 1
    summary_po_col = last_period_col + 2
    period_columns = [(start_col + idx, period) for idx, period in enumerate(periods)]
    balance_initial_sum_cols = _initial_sum_cols_for_cutoff(
        period_columns,
        dps_cutoff_end,
    )
    po_remain_period_idx = _last_by_day_period_index(period_columns)

    fills = {
        "Demand": PatternFill("solid", fgColor="EAF4FF"),
        "ETA": PatternFill("solid", fgColor="FFF4D6"),
        "Balance": PatternFill("solid", fgColor="EAF7EA"),
    }
    row_idx = 5
    demand_rows = eta_rows = other_rows = balance_rows = 0
    balance_row_indices: list[int] = []
    for part in parts:
        demand_row = row_idx
        _write_static_cells(
            ws,
            row_idx,
            part,
            "Demand",
            source_lookup_formulas=source_lookup_formulas,
        )
        for offset, value in enumerate(part.demand, start=start_col):
            write_number_cell(ws.cell(row_idx, offset), clean_number(value))
        _write_formula_cell(ws.cell(row_idx, summary_demand_col), _sum_period_formula(row_idx, period_columns))
        demand_rows += 1
        row_idx += 1

        schedules = eta_schedule_for_records(
            periods,
            part.open_po,
            demand=part.demand,
            over_shortage=part.shortage.over_shortage if part.shortage else 0.0,
            initial_sum_cols=balance_initial_sum_cols,
            period_start_col=start_col,
            default_lead_days=default_eta_lead_days,
            lead_days_by_supplier_site=eta_lead_days_by_supplier_site,
        )
        po_by_key: dict[str, OpenPoRecord] = {}
        for record in part.open_po:
            po_by_key.setdefault(record.key, record)

        eta_row_indices: list[int] = []
        eta_items = list(schedules.items())
        if not eta_items:
            eta_items = [("", [0.0] * len(periods))]
        for key, schedule in eta_items:
            eta_row = row_idx
            eta_row_indices.append(eta_row)
            record = po_by_key.get(key)
            _write_static_cells(
                ws,
                row_idx,
                part,
                "ETA",
                key=key,
                po=record,
                source_lookup_formulas=source_lookup_formulas,
            )
            if source_lookup_formulas:
                _write_formula_cell(ws.cell(row_idx, CTB_PO_REMAIN_COL), _open_po_lookup_formula(row_idx))
            else:
                write_number_cell(
                    ws.cell(row_idx, CTB_PO_REMAIN_COL),
                    clean_number(sum(
                        item.quantity_due
                        for item in part.open_po
                        if item.key == key
                    )),
                )
            _write_formula_cell(ws.cell(row_idx, CTB_TOTAL_COL), _sum_period_formula(row_idx, period_columns))
            _write_formula_cell(ws.cell(row_idx, summary_po_col), _sum_period_formula(row_idx, period_columns))
            for idx, value in enumerate(schedule):
                write_number_cell(ws.cell(row_idx, start_col + idx), clean_number(value))
            eta_rows += 1
            row_idx += 1

        other_row = row_idx
        _write_static_cells(
            ws,
            row_idx,
            part,
            "other",
            source_lookup_formulas=source_lookup_formulas,
        )
        for offset in range(start_col, last_period_col + 1):
            write_number_cell(ws.cell(row_idx, offset), 0)
        other_rows += 1
        row_idx += 1

        balance_row = row_idx
        _write_static_cells(
            ws,
            row_idx,
            part,
            "Balance",
            source_lookup_formulas=source_lookup_formulas,
        )
        if part.shortage:
            po_remain_formula = _po_remain_formula(balance_row, period_columns, po_remain_period_idx)
            if po_remain_formula is not None:
                _write_formula_cell(ws.cell(row_idx, CTB_PO_REMAIN_COL), po_remain_formula)
            else:
                write_number_cell(ws.cell(row_idx, CTB_PO_REMAIN_COL), clean_number(part.shortage.po_remain))
        _write_balance_formulas(
            ws,
            balance_row,
            demand_row,
            eta_row_indices,
            [other_row],
            period_columns,
            balance_initial_sum_cols,
        )
        balance_row_indices.append(balance_row)
        balance_rows += 1
        row_idx += 1

    for row in ws.iter_rows(min_row=1, max_row=4, max_col=end_col):
        for cell in row:
            if cell.value is not None:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center")
    for row in ws.iter_rows(min_row=5, max_row=row_idx - 1, max_col=end_col):
        row_type = str(ws.cell(row[0].row, 13).value)
        fill = fills.get("Balance" if row_type.startswith("Balance") else row_type)
        if fill:
            for cell in row:
                cell.fill = fill

    _apply_ctb_negative_formatting(ws, balance_row_indices, period_columns)
    ws.freeze_panes = None
    set_filter_to_used_range(ws, end_col, row_idx - 1)
    autosize(ws, maximum=20)
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 26
    return {
        "parts": len(parts),
        "demand_rows": demand_rows,
        "eta_rows": eta_rows,
        "other_rows": other_rows,
        "balance_rows": balance_rows,
        "periods": len(periods),
    }


def _copy_template_sheet(source_ws, target_ws) -> None:
    target_ws.title = CTB_SHEET
    for col in range(1, source_ws.max_column + 1):
        copy_column_layout(source_ws, target_ws, col, col)
    for row in range(1, source_ws.max_row + 1):
        copy_row_layout(source_ws, target_ws, row, row)
        last_col = source_ws.max_column if row <= 4 else AVTC_TEMPLATE_ROW_TYPE_COL
        for col in range(1, last_col + 1):
            source = source_ws.cell(row, col)
            target = target_ws.cell(row, col)
            target.value = source.value
            copy_cell_format(source, target)

    for merged_range in source_ws.merged_cells.ranges:
        target_ws.merge_cells(str(merged_range))
    target_ws.freeze_panes = None
    target_ws.auto_filter.ref = source_ws.auto_filter.ref
    target_ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines


def _template_period_columns(ws) -> list[tuple[int, Period]]:
    periods: list[tuple[int, Period]] = []
    for col in range(AVTC_TEMPLATE_FIRST_PERIOD_COL, ws.max_column + 1):
        start = _parse_date(ws.cell(4, col).value)
        if start is None:
            if periods:
                break
            continue
        periods.append(
            (
                col,
                Period(
                    label=start.isoformat(),
                    start=start,
                    header1="" if ws.cell(1, col).value is None else str(ws.cell(1, col).value),
                    header2="" if ws.cell(2, col).value is None else str(ws.cell(2, col).value),
                    header3="" if ws.cell(3, col).value is None else str(ws.cell(3, col).value),
                    header4=start.isoformat(),
                    source_col=col,
                ),
            )
        )
    return periods


def _grid_cell_value(
    rows: Sequence[Sequence[Any]],
    row_idx: int,
    col_idx: int,
) -> Any:
    if row_idx < 1 or col_idx < 1 or row_idx > len(rows):
        return None
    row = rows[row_idx - 1]
    if col_idx > len(row):
        return None
    return row[col_idx - 1]


def _fixed_template_period_columns_from_rows(
    rows: Sequence[Sequence[Any]],
    max_column: int,
) -> list[tuple[int, Period]]:
    """Build fixed-template periods from one streamed CTB sheet."""
    periods: list[tuple[int, Period]] = []
    for col in range(AVTC_TEMPLATE_FIRST_PERIOD_COL, max_column + 1):
        start = _parse_date(_grid_cell_value(rows, 4, col))
        if start is None:
            if periods:
                break
            continue
        periods.append(
            (
                col,
                Period(
                    label=start.isoformat(),
                    start=start,
                    header1=_cell_text(_grid_cell_value(rows, 1, col)),
                    header2=_cell_text(_grid_cell_value(rows, 2, col)),
                    header3=_cell_text(_grid_cell_value(rows, 3, col)),
                    header4=start.isoformat(),
                    source_col=col,
                ),
            )
        )
    return periods


def _template_summary_columns(ws, last_period_col: int) -> dict[str, int]:
    columns = {}
    for col in range(last_period_col + 1, ws.max_column + 1):
        label = normalize_label(ws.cell(4, col).value)
        if label:
            columns.setdefault(label, col)
    return columns


def _cell_text(value) -> str:
    return "" if value is None else str(value).strip()


def _ctb_row_type(ws, row_idx: int) -> str:
    return _cell_text(ws.cell(row_idx, AVTC_TEMPLATE_ROW_TYPE_COL).value)


def _is_balance_row_type(row_type: str) -> bool:
    return row_type.casefold().startswith("balance")


def _template_part_for_row(
    ws,
    row_idx: int,
    periods: Sequence[Period],
    parts_by_part: dict[str, CtbPart],
    shortage: dict[str, ShortageRecord],
) -> CtbPart | None:
    part_no = normalize_part_number(ws.cell(row_idx, 3).value)
    if not part_no:
        return None
    part = parts_by_part.get(part_no)
    if part is not None:
        if part.shortage is None and part_no in shortage:
            part.shortage = shortage[part_no]
        return part
    return CtbPart(
        part=part_no,
        demand=[0.0] * len(periods),
        shortage=shortage.get(part_no),
    )


def _compact_period_text(value: str) -> str:
    return re.sub(r"[^0-9a-z]+", "", str(value).strip().casefold())


def _is_by_day_period(period: Period) -> bool:
    return normalize_label(period.header3) in WEEKDAY_LABELS


def _month_period_key(period: Period) -> str | None:
    for text in (period.header2, period.label, period.header4):
        key = _compact_period_text(text)
        if MONTH_PERIOD_KEY_RE.match(key):
            return key.removesuffix("fcst")
    return None


def _forecast_period_label(period: Period) -> str | None:
    for text in (period.header2, period.label, period.header4):
        key = _compact_period_text(text)
        if key.endswith("fcst") and MONTH_PERIOD_KEY_RE.match(key):
            month_key = key.removesuffix("fcst")
            return f"{month_key[:3].title()}{month_key[3:]}FCST"
    return None


def _week_period_key(period: Period) -> str | None:
    if _is_by_day_period(period):
        return None
    for text in (period.header2, period.label):
        key = _compact_period_text(text)
        if WEEK_PERIOD_KEY_RE.match(key):
            return key
    return None


def _period_index_for_cutoff(
    period_columns: Sequence[tuple[int, Period]],
    cutoff_end: dt.date,
) -> int | None:
    """Find the period containing a DPS cutoff date.

    Daily columns use their exact date. Weekly columns use their buyer-week
    start date and therefore cover the following six dates as well (for
    example, the 2026-10-03 WK41 column covers through 2026-10-09).
    """
    for idx, (_col, period) in enumerate(period_columns):
        if period.start == cutoff_end and (
            _is_by_day_period(period) or _week_period_key(period) is not None
        ):
            return idx

    for idx, (_col, period) in enumerate(period_columns):
        if period.start is None or _week_period_key(period) is None:
            continue
        period_end = period.start + dt.timedelta(days=6)
        if period.start <= cutoff_end <= period_end:
            return idx
    return None


def _values_for_template_periods(
    source_periods: Sequence[Period],
    source_values: Sequence[float],
    template_periods: Sequence[Period],
) -> list[float]:
    source_by_date: dict[dt.date, float] = {}
    source_month: dict[str, float] = {}
    source_week: dict[str, float] = {}
    source_days: list[tuple[dt.date, float]] = []
    for idx, period in enumerate(source_periods):
        if idx >= len(source_values):
            continue
        value = source_values[idx]
        month_key = _month_period_key(period)
        if month_key:
            source_month[month_key] = source_month.get(month_key, 0.0) + value
            continue
        week_key = _week_period_key(period)
        if week_key:
            source_week[week_key] = source_week.get(week_key, 0.0) + value
            continue
        if period.start is not None:
            source_by_date[period.start] = source_by_date.get(period.start, 0.0) + value
            if _is_by_day_period(period):
                source_days.append((period.start, value))

    values = []
    for period in template_periods:
        month_key = _month_period_key(period)
        if month_key:
            values.append(source_month.get(month_key, 0.0))
            continue
        week_key = _week_period_key(period)
        if week_key:
            if week_key in source_week:
                values.append(source_week[week_key])
            elif period.start is not None:
                period_end = period.start + dt.timedelta(days=6)
                values.append(
                    sum(value for date, value in source_days if period.start <= date <= period_end)
                )
            else:
                values.append(0.0)
            continue
        values.append(source_by_date.get(period.start, 0.0) if period.start is not None else 0.0)
    return values


def _clear_cell(cell) -> None:
    cell.value = None


def _write_period_values(
    ws,
    row_idx: int,
    period_columns: Sequence[tuple[int, Period]],
    values: Sequence[float],
    *,
    write_zero: bool = False,
) -> None:
    for idx, (col, _period) in enumerate(period_columns):
        value = values[idx] if idx < len(values) else 0.0
        if value or write_zero:
            write_number_cell(ws.cell(row_idx, col), clean_number(value))


def _clear_tail_values(ws, row_idx: int, first_col: int) -> None:
    # Data rows only copy A:M from the template, so computed tail cells have no stale values.
    return


def _rewrite_sheet_references(wb, old_name: str, new_name: str) -> None:
    """Update formulas after renaming the source CTB sheet.

    BOM1 in the 1123 workbook refers to the source sheet as ``CTB-排程``.
    CTB-only output exposes the same sheet as ``CTB``; leaving those formulas
    unchanged makes Calc report ``#NAME?`` even though the source data is valid.
    """
    if old_name == new_name:
        return
    old_quoted = f"'{old_name}'!"
    new_quoted = f"'{new_name}'!"
    old_plain = f"{old_name}!"
    new_plain = f"{new_name}!"
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if not isinstance(value, str) or not value.startswith("="):
                    continue
                updated = value.replace(old_quoted, new_quoted).replace(old_plain, new_plain)
                if updated != value:
                    cell.value = updated


def _remove_external_formula_references(wb) -> None:
    """Make the embedded CTB support sheets self-contained.

    Some historical AVTC support sheets contain formulas such as
    ``VLOOKUP(...,[1]DPS整理後!...)``.  Those workbook links are not available in
    CTB-only mode and are interpreted differently by Excel and LibreOffice.
    If the referenced sheet is embedded in this workbook, rewrite the formula
    to an internal sheet reference.  Otherwise remove the unusable formula;
    keeping it would make the support sheet display ``#NAME?`` when opened.
    """
    sheet_names = {ws.title for ws in wb.worksheets}
    external_ref_pattern = re.compile(r"\[([^\]]+)\]([^!]+)!")

    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if not isinstance(value, str) or not value.startswith("="):
                    continue
                if "[" not in value or "]" not in value:
                    continue

                unresolved = False

                def replace_reference(match: re.Match[str]) -> str:
                    nonlocal unresolved
                    external_sheet = match.group(2)
                    if external_sheet in sheet_names:
                        return f"'{external_sheet}'!"
                    unresolved = True
                    return match.group(0)

                updated = external_ref_pattern.sub(replace_reference, value)
                if unresolved:
                    cell.value = None
                elif updated != value:
                    cell.value = updated

    # Do not preserve externalLink XML parts when saving the self-contained
    # CTB output.  This also prevents Excel/LibreOffice link prompts.
    external_links = getattr(wb, "_external_links", None)
    if external_links is not None:
        external_links.clear()


def _write_avtc_template_static(ws, row_idx: int, part: CtbPart, row_type: str) -> None:
    """Rewrite only AVTC's calculated columns and preserve 1123 static fields."""
    existing_model = ws.cell(row_idx, 2).value
    _write_optional_text_cell(ws.cell(row_idx, 2), part.model or existing_model)
    write_text_cell(ws.cell(row_idx, 3), part.part)
    _clear_cell(ws.cell(row_idx, 4))
    _clear_cell(ws.cell(row_idx, AVTC_TEMPLATE_OVER_SHORTAGE_COL))
    _clear_cell(ws.cell(row_idx, AVTC_TEMPLATE_PO_REMAIN_COL))
    _clear_cell(ws.cell(row_idx, AVTC_TEMPLATE_TOTAL_COL))
    write_text_cell(ws.cell(row_idx, AVTC_TEMPLATE_ROW_TYPE_COL), row_type)


def _write_template_part_static(
    ws,
    row_idx: int,
    part: CtbPart,
    row_type: str,
    *,
    source_lookup_formulas: bool = True,
) -> None:
    _write_avtc_template_static(ws, row_idx, part, row_type)
    if row_type.casefold().startswith("balance") and part.shortage:
        if source_lookup_formulas:
            _write_formula_cell(
                ws.cell(row_idx, AVTC_TEMPLATE_OVER_SHORTAGE_COL),
                _over_shortage_lookup_formula(row_idx),
            )
        else:
            write_number_cell(
                ws.cell(row_idx, AVTC_TEMPLATE_OVER_SHORTAGE_COL),
                clean_number(part.shortage.over_shortage),
            )


def _write_template_eta_static(
    ws,
    row_idx: int,
    _part: CtbPart,
    record: OpenPoRecord | None,
) -> None:
    if record is None:
        _clear_cell(ws.cell(row_idx, 4))
        return
    _write_formula_cell(
        ws.cell(row_idx, 4),
        f"={_cell_ref(row_idx, 3)}&{_cell_ref(row_idx, AVTC_TEMPLATE_CODE_COL)}",
    )


def _formula_sum_col_range(formula) -> tuple[int, int] | None:
    if not isinstance(formula, str):
        return None
    match = re.search(
        r"(?:SUM|SUBTOTAL)\(\s*(?:\d+\s*,\s*)?\$?([A-Z]+)\$?\d+:\$?([A-Z]+)\$?\d+",
        formula,
        re.IGNORECASE,
    )
    if match is None:
        return None
    return (
        column_index_from_string(match.group(1)),
        column_index_from_string(match.group(2)),
    )


def _formula_negative_ref_col(formula) -> int | None:
    if not isinstance(formula, str):
        return None
    match = re.search(r"-\$?([A-Z]+)\$?\d+\s*$", formula)
    if match is None:
        return None
    return column_index_from_string(match.group(1))


def _period_index_for_column(period_columns: Sequence[tuple[int, Period]], target_col: int | None) -> int | None:
    if target_col is None:
        return None
    for idx, (col, _period) in enumerate(period_columns):
        if col == target_col:
            return idx
    return None


def _last_by_day_period_index(period_columns: Sequence[tuple[int, Period]]) -> int | None:
    last_idx = None
    for idx, (_col, period) in enumerate(period_columns):
        if _is_by_day_period(period):
            last_idx = idx
    return last_idx


def _initial_sum_cols_for_cutoff(
    period_columns: Sequence[tuple[int, Period]],
    cutoff_end: dt.date | None,
) -> tuple[int, int] | None:
    """Return the absolute columns used to seed Balance through the DPS cutoff."""
    if cutoff_end is None or not period_columns:
        return None

    cutoff_idx = _period_index_for_cutoff(period_columns, cutoff_end)
    if cutoff_idx is None:
        raise SystemExit(
            f"CTB 找不到涵蓋 DPS cutoff 日期 {cutoff_end.isoformat()} 的期間欄位"
        )

    first_sum_idx = 1
    if cutoff_idx < first_sum_idx:
        first_col = period_columns[0][0]
        return first_col, first_col - 1
    return period_columns[first_sum_idx][0], period_columns[cutoff_idx][0]


def _process_template_group(
    ws,
    formula_ws,
    group_rows: Sequence[int],
    source_periods: Sequence[Period],
    period_columns: Sequence[tuple[int, Period]],
    summary_columns: dict[str, int],
    parts_by_part: dict[str, CtbPart],
    shortage_records: dict[str, ShortageRecord],
    open_po_by_key: dict[str, list[OpenPoRecord]],
    *,
    balance_initial_sum_cols: tuple[int, int] | None = None,
    default_eta_lead_days: int = ETA_LEAD_DAYS,  # retained for API compatibility
    eta_lead_days_by_supplier_site: Mapping[str, int] | None = None,  # AVTC no longer uses this
) -> dict[str, Any]:
    first_row = group_rows[0]
    template_periods = [period for _col, period in period_columns]
    part = _template_part_for_row(ws, first_row, source_periods, parts_by_part, shortage_records)
    if part is None:
        return {
            "demand_rows": 0,
            "eta_rows": 0,
            "other_rows": 0,
            "balance_rows": 0,
            "eta_report_rows": [],
        }

    demand_values = _values_for_template_periods(source_periods, part.demand, template_periods)
    stats = {"demand_rows": 0, "eta_rows": 0, "other_rows": 0, "balance_rows": 0}
    first_tail_col = period_columns[-1][0] + 1 if period_columns else ws.max_column + 1
    po_remain_period_idx = _last_by_day_period_index(period_columns)
    demand_row_indices: list[int] = []
    eta_row_indices: list[int] = []
    other_row_indices: list[int] = []
    eta_row_specs: list[tuple[int, str, str]] = []
    eta_report_rows: list[EtaReportRow] = []

    initial_sum_cols = balance_initial_sum_cols
    if initial_sum_cols is None:
        for row_idx in group_rows:
            if _is_balance_row_type(_ctb_row_type(ws, row_idx)):
                initial_sum_cols = _formula_sum_col_range(
                    formula_ws.cell(row_idx, period_columns[0][0]).value
                )
                break

    eta_keys: dict[int, str] = {}
    for row_idx in group_rows:
        if _ctb_row_type(ws, row_idx).casefold() != "eta":
            continue
        key = normalize_part_number(ws.cell(row_idx, 4).value)
        eta_keys[row_idx] = key
        eta_row_specs.append(
            (
                row_idx,
                key,
                _cell_text(ws.cell(row_idx, AVTC_TEMPLATE_TYPE_COL).value),
            )
        )
    eta_schedules = avtc_eta_schedule_for_template_rows(
        template_periods,
        eta_row_specs,
        demand=demand_values,
        other=[0.0] * len(template_periods),
        over_shortage=part.shortage.over_shortage if part.shortage else 0.0,
        initial_sum_cols=initial_sum_cols,
        period_start_col=period_columns[0][0],
    )

    for row_idx in group_rows:
        row_type = _ctb_row_type(ws, row_idx)
        if row_type.casefold() == "demand":
            demand_row_indices.append(row_idx)
            _write_template_part_static(ws, row_idx, part, row_type)
            _write_period_values(ws, row_idx, period_columns, demand_values, write_zero=True)
            _clear_tail_values(ws, row_idx, first_tail_col)
            demand_col = summary_columns.get("demand")
            if demand_col:
                demand_sum_range = _formula_sum_col_range(formula_ws.cell(row_idx, demand_col).value)
                _write_formula_cell(
                    ws.cell(row_idx, demand_col),
                    _sum_period_formula(row_idx, period_columns, demand_sum_range),
                )
            stats["demand_rows"] += 1
        elif row_type.casefold() == "eta":
            eta_row_indices.append(row_idx)
            key = eta_keys[row_idx]
            records = open_po_by_key.get(key, [])
            schedule = eta_schedules.get(row_idx, [0.0] * len(template_periods))
            _write_template_part_static(ws, row_idx, part, row_type)
            _write_template_eta_static(ws, row_idx, part, records[0] if records else None)
            _write_formula_cell(
                ws.cell(row_idx, AVTC_TEMPLATE_PO_REMAIN_COL),
                _open_po_lookup_formula(row_idx),
            )
            _write_formula_cell(
                ws.cell(row_idx, AVTC_TEMPLATE_TOTAL_COL),
                _sum_period_formula(row_idx, period_columns),
            )
            _write_period_values(ws, row_idx, period_columns, schedule)
            _clear_tail_values(ws, row_idx, first_tail_col)
            if records or any(schedule):
                eta_report_rows.append(
                    EtaReportRow(
                        model=part.model,
                        part_no=part.part,
                        po_remain=sum(record.quantity_due for record in records),
                        vendor=_eta_report_vendor(part, records),
                        eta=schedule,
                    )
                )
            stats["eta_rows"] += 1
        elif row_type.casefold() == "other":
            other_row_indices.append(row_idx)
            _write_template_part_static(ws, row_idx, part, row_type)
            _write_period_values(ws, row_idx, period_columns, [0.0] * len(template_periods))
            _clear_tail_values(ws, row_idx, first_tail_col)
            stats["other_rows"] += 1

    demand_row = demand_row_indices[0] if demand_row_indices else first_row
    for row_idx in group_rows:
        row_type = _ctb_row_type(ws, row_idx)
        if not _is_balance_row_type(row_type):
            continue
        initial_sum_cols = _formula_sum_col_range(formula_ws.cell(row_idx, period_columns[0][0]).value)
        _write_template_part_static(ws, row_idx, part, row_type)
        po_remain_idx = po_remain_period_idx
        if po_remain_idx is None:
            po_remain_ref_col = _formula_negative_ref_col(
                formula_ws.cell(row_idx, AVTC_TEMPLATE_PO_REMAIN_COL).value
            )
            po_remain_idx = _period_index_for_column(period_columns, po_remain_ref_col)
        po_remain_formula = _po_remain_formula(
            row_idx,
            period_columns,
            po_remain_idx,
            over_shortage_col=AVTC_TEMPLATE_OVER_SHORTAGE_COL,
        )
        if part.shortage is not None and po_remain_formula is not None:
            _write_formula_cell(ws.cell(row_idx, AVTC_TEMPLATE_PO_REMAIN_COL), po_remain_formula)
        elif part.shortage is not None:
            write_number_cell(
                ws.cell(row_idx, AVTC_TEMPLATE_PO_REMAIN_COL),
                clean_number(part.shortage.po_remain),
            )
        else:
            _clear_cell(ws.cell(row_idx, AVTC_TEMPLATE_PO_REMAIN_COL))
        _write_balance_formulas(
            ws,
            row_idx,
            demand_row,
            eta_row_indices,
            other_row_indices,
            period_columns,
            initial_sum_cols,
            over_shortage_col=AVTC_TEMPLATE_OVER_SHORTAGE_COL,
        )
        _clear_tail_values(ws, row_idx, first_tail_col)
        stats["balance_rows"] += 1

    stats["eta_report_rows"] = eta_report_rows
    return stats


def write_ctb_from_template(
    wb: Workbook,
    template_path: Path,
    source_periods: Sequence[Period],
    parts_by_part: dict[str, CtbPart],
    shortage_records: dict[str, ShortageRecord],
    open_po_records: Sequence[OpenPoRecord],
    *,
    dps_cutoff_end: dt.date | None = None,
    default_eta_lead_days: int = ETA_LEAD_DAYS,
    eta_lead_days_by_supplier_site: Mapping[str, int] | None = None,
) -> dict:
    template_wb = load_workbook(template_path, data_only=True)
    formula_wb = load_workbook(template_path, data_only=False)
    try:
        template_name = _ctb_template_sheet_name(template_wb)
        formula_name = _ctb_template_sheet_name(formula_wb)
        if template_name is None or formula_name is None:
            raise SystemExit(
                f"{template_path.name} 內找不到名稱包含 {CTB_TEMPLATE_SHEET_KEYWORD!r} 的工作表"
            )
        template_ws = template_wb[template_name]
        formula_ws = formula_wb[formula_name]
        ws = wb.active
        _copy_template_sheet(template_ws, ws)

        period_columns = _template_period_columns(ws)
        if not period_columns:
            raise SystemExit(f"{template_path.name} 的 CTB 找不到日期期間欄")
        balance_initial_sum_cols = _initial_sum_cols_for_cutoff(
            period_columns,
            dps_cutoff_end,
        )
        summary_columns = _template_summary_columns(ws, period_columns[-1][0])
        open_po_by_key: dict[str, list[OpenPoRecord]] = defaultdict(list)
        for record in open_po_records:
            open_po_by_key[record.key].append(record)

        row_idx = 5
        demand_rows = eta_rows = other_rows = balance_rows = 0
        template_parts = set()
        eta_report_rows: list[EtaReportRow] = []
        while row_idx <= ws.max_row:
            row_type = _ctb_row_type(ws, row_idx)
            if row_type.casefold() != "demand":
                row_idx += 1
                continue
            group_start = row_idx
            row_idx += 1
            while row_idx <= ws.max_row and _ctb_row_type(ws, row_idx).casefold() != "demand":
                row_idx += 1
            group_rows = list(range(group_start, row_idx))
            part_no = normalize_part_number(ws.cell(group_start, 3).value)
            if part_no:
                template_parts.add(part_no)
            stats = _process_template_group(
                ws,
                formula_ws,
                group_rows,
                source_periods,
                period_columns,
                summary_columns,
                parts_by_part,
                shortage_records,
                open_po_by_key,
                balance_initial_sum_cols=balance_initial_sum_cols,
                default_eta_lead_days=default_eta_lead_days,
                eta_lead_days_by_supplier_site=eta_lead_days_by_supplier_site,
            )
            demand_rows += stats["demand_rows"]
            eta_rows += stats["eta_rows"]
            other_rows += stats["other_rows"]
            balance_rows += stats["balance_rows"]
            eta_report_rows.extend(stats.get("eta_report_rows", []))

        balance_row_indices = [
            row
            for row in range(5, ws.max_row + 1)
            if _is_balance_row_type(_ctb_row_type(ws, row))
        ]
        _apply_ctb_negative_formatting(
            ws,
            balance_row_indices,
            period_columns,
            over_shortage_col=AVTC_TEMPLATE_OVER_SHORTAGE_COL,
        )
        set_filter_to_used_range(ws, ws.max_column, ws.max_row)
        return {
            "mode": "template",
            "parts": len(template_parts),
            "demand_rows": demand_rows,
            "eta_rows": eta_rows,
            "other_rows": other_rows,
            "balance_rows": balance_rows,
            "periods": len(period_columns),
            "template_rows": ws.max_row,
            "template_source": template_path,
            "template_sheet": template_name,
            "eta_periods": tuple(period for _col, period in period_columns),
            "eta_report_rows": eta_report_rows,
        }
    finally:
        template_wb.close()
        formula_wb.close()


def _generate_fixed_avtc_ctb_from_template(
    template_path: Path,
    output_path: Path,
    eta_output_path: Path | None = None,
    *,
    eta_progress_callback: Callable[[], None] | None = None,
) -> dict:
    """Schedule ETA directly in the fixed AVTC CTB workbook.

    This is intentionally separate from :func:`generate_ctb`.  The latter
    reconstructs demand from DPS+PP/BOM and is used by the legacy CTB flow;
    this flow treats the CTB workbook as the source/template and changes only
    ETA period cells.  The large manual-comparison sheet is removed from a
    temporary XLSX view before openpyxl reads the workbook.
    """
    if not workbook_is_fixed_avtc_template(template_path):
        raise SystemExit(
            "AVTC CTB 找不到可用的 CTB 核心欄位，請確認日期期間、類別與"
            "Demand/ETA/Other/Balance 列都能被辨識。"
        )

    with _temporary_ctb_source_view(
        template_path,
        template_path,
        template_path,
        template_path,
    ) as (_bom_path, _open_po_path, _shortage_path, effective_template_path):
        # The fixed AVTC flow only reads the CTB sheet.  Loading the filtered
        # workbook in normal mode materializes every support sheet (especially
        # BOM1's very wide used range) and can consume many GB of RAM.  Stream
        # the CTB sheet into compact value/formula rows instead; the original
        # package is patched directly below so all support sheets and styles
        # remain intact in the output.
        values_wb = load_workbook(
            effective_template_path,
            read_only=True,
            data_only=True,
            keep_links=False,
        )
        formula_wb = load_workbook(
            effective_template_path,
            read_only=True,
            data_only=False,
            keep_links=False,
        )
        try:
            values_name = _ctb_template_sheet_name(values_wb)
            formula_name = _ctb_template_sheet_name(formula_wb)
            if values_name is None or formula_name is None:
                raise SystemExit(
                    f"{template_path.name} 內找不到名稱包含 {CTB_TEMPLATE_SHEET_KEYWORD!r} 的工作表"
                )
            missing_dependencies = [
                sheet_name
                for sheet_name in (
                    CTB_BOM_SHEET,
                    CTB_OVER_SHORTAGE_SHEET,
                    CTB_OPEN_PO_SHEET,
                    *CTB_FORMULA_DEPENDENCY_SHEETS,
                )
                if _sheet_name(values_wb, sheet_name) is None
            ]
            if missing_dependencies:
                raise SystemExit(
                    f"{template_path.name} 缺少 CTB 公式相依工作表："
                    + ", ".join(missing_dependencies)
                )
            values_ws = values_wb[values_name]
            formula_ws = formula_wb[formula_name]
            values_rows = tuple(values_ws.iter_rows(values_only=True))
            formula_rows = tuple(formula_ws.iter_rows(values_only=True))
            template_rows = values_ws.max_row
            template_columns = values_ws.max_column

            period_columns = _fixed_template_period_columns_from_rows(
                values_rows,
                template_columns,
            )
            if not period_columns:
                raise SystemExit(f"{template_path.name} 的 CTB 找不到日期期間欄")
            periods = [period for _col, period in period_columns]

            demand_rows = eta_rows = other_rows = balance_rows = 0
            template_parts: set[str] = set()
            eta_report_rows: list[EtaReportRow] = []
            balance_row_numbers: list[int] = []
            eta_updates: dict[tuple[int, int], float | None] = {}

            row_idx = 5
            while row_idx <= template_rows:
                if _cell_text(
                    _grid_cell_value(values_rows, row_idx, AVTC_TEMPLATE_ROW_TYPE_COL)
                ).casefold() != "demand":
                    row_idx += 1
                    continue

                group_start = row_idx
                row_idx += 1
                while (
                    row_idx <= template_rows
                    and _cell_text(
                        _grid_cell_value(values_rows, row_idx, AVTC_TEMPLATE_ROW_TYPE_COL)
                    ).casefold()
                    != "demand"
                ):
                    row_idx += 1
                group_rows = list(range(group_start, row_idx))
                part_no = normalize_part_number(
                    _grid_cell_value(values_rows, group_start, 3)
                )
                if part_no:
                    template_parts.add(part_no)

                demand_row = group_start
                other_row_indices = [
                    row
                    for row in group_rows
                    if _cell_text(
                        _grid_cell_value(values_rows, row, AVTC_TEMPLATE_ROW_TYPE_COL)
                    ).casefold()
                    == "other"
                ]
                balance_row = next(
                    (
                        row
                        for row in group_rows
                        if _is_balance_row_type(
                            _cell_text(
                                _grid_cell_value(
                                    values_rows,
                                    row,
                                    AVTC_TEMPLATE_ROW_TYPE_COL,
                                )
                            )
                        )
                    ),
                    None,
                )
                eta_row_indices = [
                    row
                    for row in group_rows
                    if _cell_text(
                        _grid_cell_value(values_rows, row, AVTC_TEMPLATE_ROW_TYPE_COL)
                    ).casefold()
                    == "eta"
                ]

                demand_values = [
                    numeric(_grid_cell_value(values_rows, demand_row, col))
                    for col, _period in period_columns
                ]
                other_values = [
                    sum(
                        numeric(_grid_cell_value(values_rows, row, col))
                        for row in other_row_indices
                    )
                    for col, _period in period_columns
                ]
                eta_specs = [
                    (
                        row,
                        _cell_text(_grid_cell_value(values_rows, row, 4)),
                        _cell_text(
                            _grid_cell_value(
                                values_rows,
                                row,
                                AVTC_TEMPLATE_TYPE_COL,
                            )
                        ),
                    )
                    for row in eta_row_indices
                ]
                initial_sum_cols = None
                over_shortage = 0.0
                if balance_row is not None:
                    initial_sum_cols = _formula_sum_col_range(
                        _grid_cell_value(
                            formula_rows,
                            balance_row,
                            period_columns[0][0],
                        )
                    )
                    over_shortage = numeric(
                        _grid_cell_value(
                            values_rows,
                            balance_row,
                            AVTC_TEMPLATE_OVER_SHORTAGE_COL,
                        )
                    )

                schedules = avtc_eta_schedule_for_template_rows(
                    periods,
                    eta_specs,
                    demand=demand_values,
                    other=other_values,
                    over_shortage=over_shortage,
                    initial_sum_cols=initial_sum_cols,
                    period_start_col=period_columns[0][0],
                )

                for row in eta_row_indices:
                    for col, _period in period_columns:
                        eta_updates[(row, col)] = None
                    schedule = schedules.get(row, [0.0] * len(periods))
                    for idx, (col, _period) in enumerate(period_columns):
                        value = schedule[idx] if idx < len(schedule) else 0.0
                        if value:
                            eta_updates[(row, col)] = clean_number(value)

                    key = _cell_text(_grid_cell_value(values_rows, row, 4))
                    po_remain = numeric(
                        _grid_cell_value(
                            values_rows,
                            row,
                            AVTC_TEMPLATE_PO_REMAIN_COL,
                        )
                    )
                    if key or po_remain or any(schedule):
                        eta_report_rows.append(
                            EtaReportRow(
                                model=_cell_text(_grid_cell_value(values_rows, row, 2)),
                                part_no=_cell_text(_grid_cell_value(values_rows, row, 3)),
                                po_remain=po_remain,
                                vendor=_cell_text(
                                    _grid_cell_value(
                                        values_rows,
                                        row,
                                        AVTC_TEMPLATE_VENDOR_COL,
                                    )
                                ),
                                eta=schedule,
                            )
                        )

                demand_rows += 1
                eta_rows += len(eta_row_indices)
                other_rows += len(other_row_indices)
                if balance_row is not None:
                    balance_rows += 1
                    balance_row_numbers.append(balance_row)
        finally:
            values_wb.close()
            formula_wb.close()

        _save_fixed_ctb_with_patched_eta(
            effective_template_path,
            output_path,
            formula_name,
            eta_updates,
            balance_row_numbers,
            period_columns,
        )

        eta_info: dict[str, int | Path | None] = {
            "output": None,
            "rows": 0,
            "periods": 0,
        }
        if eta_output_path is not None:
            if eta_progress_callback is not None:
                eta_progress_callback()
            eta_info = write_eta_report(
                eta_output_path,
                periods,
                eta_report_rows,
            )

    return {
        "mode": "template-only",
        "parts": len(template_parts),
        "demand_rows": demand_rows,
        "eta_rows": eta_rows,
        "other_rows": other_rows,
        "balance_rows": balance_rows,
        "periods": len(periods),
        "template_rows": template_rows,
        "template_source": template_path,
        "template_sheet": values_name,
        "eta_periods": tuple(periods),
        "eta_output": eta_info["output"],
        "eta_report_rows": eta_info["rows"],
        "eta_report_periods": eta_info["periods"],
        "output": output_path,
    }


def _flexible_template_periods(ws, layout: Mapping[str, Any]) -> list[tuple[int, Period]]:
    date_row = int(layout["date_header_row"])
    periods: list[tuple[int, Period]] = []
    for col in layout["period_columns"]:
        start = _parse_date(ws.cell(date_row, col).value)
        if start is None:
            continue

        def header(offset: int) -> str:
            row = date_row + offset
            if row < 1:
                return ""
            value = ws.cell(row, col).value
            return "" if value is None else str(value)

        periods.append(
            (
                col,
                Period(
                    label=start.isoformat(),
                    start=start,
                    header1=header(-3),
                    header2=header(-2),
                    header3=header(-1) or start.strftime("%a"),
                    header4=start.isoformat(),
                    source_col=col,
                ),
            )
        )
    return periods


def _column_is_hidden(ws, column: int) -> bool:
    """Check hidden state, including grouped ColumnDimension ranges."""
    for dimension in ws.column_dimensions.values():
        if not dimension.hidden:
            continue
        if dimension.min <= column <= dimension.max:
            return True
    return False


def _schedule_period_columns(
    ws,
    period_columns: Sequence[tuple[int, Period]],
) -> list[tuple[int, Period]]:
    """Start scheduling at the first visible period in a CTB sheet.

    CTB files commonly group all historical periods into hidden column ranges.
    Those periods remain part of the workbook, but they are not part of the
    new ETA calculation.  Keeping the visible tail contiguous also preserves
    the formula chain from the first visible Balance cell onward.
    """
    first_visible = next(
        (
            index
            for index, (column, _period) in enumerate(period_columns)
            if not _column_is_hidden(ws, column)
        ),
        None,
    )
    if first_visible is None:
        return []
    return list(period_columns[first_visible:])


def _flexible_group_rows(ws, layout: Mapping[str, Any]) -> list[list[int]]:
    row_type_col = int(layout["row_type_col"])
    first_row = int(layout["date_header_row"]) + 1
    starts = [
        row
        for row in range(first_row, ws.max_row + 1)
        if _flexible_ctb_row_type(ws.cell(row, row_type_col).value) == "demand"
    ]
    return [
        list(range(start, starts[index + 1] if index + 1 < len(starts) else ws.max_row + 1))
        for index, start in enumerate(starts)
    ]


def _flexible_value_vector(ws, rows: Sequence[int], period_columns: Sequence[tuple[int, Period]]) -> list[float]:
    return [
        sum(numeric(ws.cell(row, col).value) for row in rows)
        for col, _period in period_columns
    ]


def _parse_xlsx_column_range(value: str) -> tuple[str | None, int] | None:
    """Parse a simple ``Sheet!A:A``/``$A:$A`` formula range."""
    match = re.fullmatch(
        r"(?:(?:'([^']+)'|([^!]+))!)?\$?([A-Z]+):\$?([A-Z]+)",
        value.strip(),
        re.IGNORECASE,
    )
    if match is None or match.group(3).casefold() != match.group(4).casefold():
        return None
    sheet_name = match.group(1) or match.group(2)
    return sheet_name, column_index_from_string(match.group(3).upper())


def _sumif_formula_parts(formula: Any) -> tuple[str, int, int, int] | None:
    """Return ``(source_sheet, source_key_col, local_key_col, sum_col)``."""
    if not isinstance(formula, str) or not formula.lstrip().casefold().startswith("=sumif("):
        return None
    text = formula.strip()
    if not text.endswith(")"):
        return None
    args = text[text.find("(") + 1:-1].split(",")
    if len(args) != 3:
        return None
    source_key = _parse_xlsx_column_range(args[0])
    local_key = _parse_xlsx_column_range(args[1])
    source_sum = _parse_xlsx_column_range(args[2])
    if source_key is None or local_key is None or source_sum is None:
        return None
    source_sheet = source_key[0] or source_sum[0]
    if (
        not source_sheet
        or source_key[0] is None
        or source_sum[0] is None
        or normalize_label(source_key[0]) != normalize_label(source_sum[0])
    ):
        return None
    return source_sheet, source_key[1], local_key[1], source_sum[1]


def _sumif_source_aggregate(
    source_wb,
    source_sheet_name: str,
    key_col: int,
    sum_col: int,
    cache: dict[tuple[str, int, int], dict[str, float]],
) -> dict[str, float] | None:
    cache_key = (normalize_label(source_sheet_name), key_col, sum_col)
    if cache_key in cache:
        return cache[cache_key]
    actual_sheet_name = _sheet_name(source_wb, source_sheet_name)
    if actual_sheet_name is None:
        return None
    ws = source_wb[actual_sheet_name]
    totals: dict[str, float] = defaultdict(float)
    for row in range(1, ws.max_row + 1):
        key = normalize_part_number(ws.cell(row, key_col).value)
        if key:
            totals[key] += numeric(ws.cell(row, sum_col).value)
    cache[cache_key] = dict(totals)
    return cache[cache_key]


def _fresh_flexible_formula_value(
    values_ws,
    formula_ws,
    row: int,
    col: int,
    source_wb,
    sumif_cache: dict[tuple[str, int, int], dict[str, float]],
) -> tuple[float, bool]:
    """Evaluate supported SUMIF formulas instead of trusting stale caches."""
    formula = formula_ws.cell(row, col).value
    parts = _sumif_formula_parts(formula)
    if parts is not None:
        source_sheet, source_key_col, local_key_col, sum_col = parts
        totals = _sumif_source_aggregate(
            source_wb,
            source_sheet,
            source_key_col,
            sum_col,
            sumif_cache,
        )
        if totals is not None:
            local_key = normalize_part_number(values_ws.cell(row, local_key_col).value)
            return totals.get(local_key, 0.0), True
    return numeric(values_ws.cell(row, col).value), False


def _fresh_flexible_value_vector(
    values_ws,
    formula_ws,
    rows: Sequence[int],
    period_columns: Sequence[tuple[int, Period]],
    source_wb,
    sumif_cache: dict[tuple[str, int, int], dict[str, float]],
) -> list[float]:
    return [
        sum(
            _fresh_flexible_formula_value(
                values_ws,
                formula_ws,
                row,
                col,
                source_wb,
                sumif_cache,
            )[0]
            for row in rows
        )
        for col, _period in period_columns
    ]


def _simple_arithmetic_formula_value(
    formula: Any,
    cell_values: Mapping[tuple[int, int], float],
) -> float | None:
    """Evaluate the simple +/- cell-reference formulas used by CTB Balance."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return None
    terms = re.split(r"([+-])", formula[1:].replace(" ", ""))
    total = 0.0
    sign = 1.0
    for term in terms:
        if not term:
            continue
        if term == "+":
            sign = 1.0
            continue
        if term == "-":
            sign = -1.0
            continue
        match = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", term, re.IGNORECASE)
        if match is None:
            return None
        key = (
            int(match.group(2)),
            column_index_from_string(match.group(1).upper()),
        )
        total += sign * numeric(cell_values.get(key, 0.0))
        sign = 1.0
    return total


def _flexible_eta_schedule(
    periods: Sequence[Period],
    demand: Sequence[float],
    other: Sequence[float],
    initial_balance: float,
    category: str,
    eta_rows: Sequence[int],
    baseline_balances: Sequence[float] | None = None,
) -> dict[int, list[float]]:
    """Schedule every reachable negative Balance for one flexible CTB group.

    The baseline Balance vector is calculated with visible ETA cells empty.
    Each scheduled ETA affects the following Balance periods, so the vector
    is rebuilt after every ETA by adding the cumulative prior-period ETA.
    """
    schedules = {row: [0.0] * len(periods) for row in eta_rows}
    if not periods or not eta_rows:
        return schedules

    if baseline_balances is not None:
        balances = [numeric(value) for value in baseline_balances]
    else:
        balances = [numeric(initial_balance)]
        for index in range(1, len(periods)):
            previous = balances[-1]
            demand_value = demand[index] if index < len(demand) else 0.0
            # The flexible CTB formula carries the previous period's Other and
            # ETA into the current Balance (for example, R16 uses Q15/Q14 and
            # subtracts R13).  Match that formula when finding the first
            # shortage.
            other_value = other[index - 1] if index - 1 < len(other) else 0.0
            balances.append(previous + other_value - demand_value)

    lead_days = avtc_eta_lead_days(category)
    if lead_days is None:
        return schedules

    target_row = eta_rows[0]
    scheduled_eta = [0.0] * len(periods)
    for _ in range(len(periods) + 1):
        projected_balances = [
            numeric(balance) + sum(scheduled_eta[:index])
            for index, balance in enumerate(balances)
        ]
        negative_index = next(
            (index for index, balance in enumerate(projected_balances) if balance < 0),
            None,
        )
        if negative_index is None:
            break

        shortage_date = periods[negative_index].start
        if shortage_date is None:
            break
        shortage_quantity = abs(numeric(projected_balances[negative_index]))
        if shortage_quantity <= 0:
            break
        target_index = period_index_for_date(
            periods,
            shortage_date - dt.timedelta(days=lead_days),
        )
        if target_index is None:
            break

        schedules[target_row][target_index] += clean_number(shortage_quantity)
        scheduled_eta[target_index] += shortage_quantity

        # A current-period ETA is only used by the following Balance period.
        # Stop if it cannot change the negative value just found.
        if target_index >= negative_index:
            break
    return schedules


def _flexible_formula_cache_for_group(
    values_ws,
    formula_ws,
    demand_rows: Sequence[int],
    eta_rows: Sequence[int],
    other_rows: Sequence[int],
    balance_rows: Sequence[int],
    period_columns: Sequence[tuple[int, Period]],
    demand_values: Sequence[float],
    other_values: Sequence[float],
    schedules: Mapping[int, Sequence[float]],
    source_wb,
    sumif_cache: dict[tuple[str, int, int], dict[str, float]],
) -> tuple[dict[tuple[int, int], float], list[float]]:
    """Calculate core values and cached results after ETA is regenerated."""
    updates: dict[tuple[int, int], float] = {}
    cell_values: dict[tuple[int, int], float] = {}

    # The first visible period can reference the previous, hidden period in
    # its Balance formula (for example, BX16 references BW16/BW15/BW14).
    # Seed that one-period context from the original workbook without
    # recalculating or changing the hidden history.
    if period_columns:
        previous_col = period_columns[0][0] - 1
        if previous_col > 0:
            for row in set(demand_rows) | set(eta_rows) | set(other_rows) | set(balance_rows):
                cell_values[(row, previous_col)] = numeric(
                    values_ws.cell(row, previous_col).value
                )

    for row in demand_rows:
        for col, _period in period_columns:
            value, is_supported_formula = _fresh_flexible_formula_value(
                values_ws,
                formula_ws,
                row,
                col,
                source_wb,
                sumif_cache,
            )
            cell_values[(row, col)] = value
            if is_supported_formula:
                updates[(row, col)] = clean_number(value)

    for row in eta_rows:
        schedule = schedules.get(row, ())
        for index, (col, _period) in enumerate(period_columns):
            cell_values[(row, col)] = numeric(
                schedule[index] if index < len(schedule) else 0.0
            )

    for row in other_rows:
        for col, _period in period_columns:
            cell_values[(row, col)] = numeric(values_ws.cell(row, col).value)

    balance_vectors: list[list[float]] = []
    for balance_row in balance_rows:
        balance_values: list[float] = []
        for col, _period in period_columns:
            formula = formula_ws.cell(balance_row, col).value
            if isinstance(formula, str) and formula.startswith("="):
                value = _simple_arithmetic_formula_value(formula, cell_values)
                if value is None:
                    value = numeric(values_ws.cell(balance_row, col).value)
                else:
                    updates[(balance_row, col)] = clean_number(value)
            else:
                value = numeric(values_ws.cell(balance_row, col).value)
            value = clean_number(value)
            cell_values[(balance_row, col)] = value
            balance_values.append(value)
        balance_vectors.append(balance_values)

    return updates, (balance_vectors[0] if balance_vectors else [])



def _generate_flexible_avtc_ctb_from_template(
    template_path: Path,
    output_path: Path,
    eta_output_path: Path | None = None,
    *,
    eta_progress_callback: Callable[[], None] | None = None,
) -> dict:
    """Schedule every valid alternate-buyer CTB sheet in the workbook."""
    values_wb = load_workbook(template_path, data_only=True, keep_links=False)
    formula_wb = load_workbook(
        template_path,
        data_only=False,
        keep_links=False,
    )
    try:
        candidate_sheet_names = _ctb_template_sheet_names(values_wb)
        if not candidate_sheet_names:
            raise SystemExit(f"{template_path.name} 內找不到 CTB 工作表")
        layouts = {
            sheet_name: _detect_flexible_avtc_layout(values_wb[sheet_name])
            for sheet_name in candidate_sheet_names
            if sheet_name in formula_wb.sheetnames
        }
        layouts = {
            sheet_name: layout
            for sheet_name, layout in layouts.items()
            if layout is not None
        }
        if not layouts:
            raise SystemExit(f"{template_path.name} 找不到可排程的 CTB 核心欄位")

        eta_updates_by_sheet: dict[
            str, dict[tuple[int, int], float | None]
        ] = {}
        formula_cache_updates_by_sheet: dict[
            str, dict[tuple[int, int], float]
        ] = {}
        eta_reports: dict[
            str, tuple[list[Period], list[EtaReportRow]]
        ] = {}
        sumif_cache: dict[tuple[str, int, int], dict[str, float]] = {}
        demand_rows = eta_rows = other_rows = balance_rows = 0
        total_parts: set[str] = set()
        total_periods = 0
        periods_by_sheet: dict[str, int] = {}
        scheduled_groups = 0
        skipped_categories: Counter[str] = Counter()

        for sheet_name, layout in layouts.items():
            values_ws = values_wb[sheet_name]
            formula_ws = formula_wb[sheet_name]
            all_period_columns = _flexible_template_periods(values_ws, layout)
            period_columns = _schedule_period_columns(values_ws, all_period_columns)
            if not period_columns:
                raise SystemExit(f"{sheet_name} 找不到可見的日期期間欄")
            periods = [period for _col, period in period_columns]
            periods_by_sheet[sheet_name] = len(periods)
            total_periods = max(total_periods, len(periods))
            row_type_col = int(layout["row_type_col"])
            category_col = int(layout["category_col"])
            part_col = layout.get("part_col")
            if part_col is not None:
                part_col = int(part_col)
            model_col = layout.get("model_col")
            if model_col is not None:
                model_col = int(model_col)
            vendor_col = layout.get("vendor_col")
            po_col = layout.get("po_col")
            template_parts: set[str] = set()
            eta_report_rows: list[EtaReportRow] = []
            eta_updates: dict[tuple[int, int], float | None] = {}
            formula_cache_updates: dict[tuple[int, int], float] = {}

            for group_rows in _flexible_group_rows(values_ws, layout):
                demand_row_indices = [
                    row
                    for row in group_rows
                    if _flexible_ctb_row_type(values_ws.cell(row, row_type_col).value) == "demand"
                ]
                eta_row_indices = [
                    row
                    for row in group_rows
                    if _flexible_ctb_row_type(values_ws.cell(row, row_type_col).value) == "eta"
                ]
                other_row_indices = [
                    row
                    for row in group_rows
                    if _flexible_ctb_row_type(values_ws.cell(row, row_type_col).value) == "other"
                ]
                balance_row_indices = [
                    row
                    for row in group_rows
                    if _flexible_ctb_row_type(values_ws.cell(row, row_type_col).value) == "balance"
                ]
                if not demand_row_indices:
                    continue

                part_no = (
                    normalize_part_number(values_ws.cell(group_rows[0], part_col).value)
                    if part_col is not None
                    else ""
                )
                if part_no:
                    template_parts.add(part_no)
                category = ""
                for row in group_rows:
                    value = _cell_text(values_ws.cell(row, category_col).value)
                    if value:
                        category = value
                        break

                demand_values = _fresh_flexible_value_vector(
                    values_ws,
                    formula_ws,
                    demand_row_indices,
                    period_columns,
                    values_wb,
                    sumif_cache,
                )
                other_values = _fresh_flexible_value_vector(
                    values_ws,
                    formula_ws,
                    other_row_indices,
                    period_columns,
                    values_wb,
                    sumif_cache,
                )
                initial_balance = 0.0
                if balance_row_indices:
                    initial_balance = _fresh_flexible_formula_value(
                        values_ws,
                        formula_ws,
                        balance_row_indices[0],
                        period_columns[0][0],
                        values_wb,
                        sumif_cache,
                    )[0]
                empty_schedules = {
                    row: [0.0] * len(periods)
                    for row in eta_row_indices
                }
                _, baseline_balances = _flexible_formula_cache_for_group(
                    values_ws,
                    formula_ws,
                    demand_row_indices,
                    eta_row_indices,
                    other_row_indices,
                    balance_row_indices,
                    period_columns,
                    demand_values,
                    other_values,
                    empty_schedules,
                    values_wb,
                    sumif_cache,
                )
                schedules = _flexible_eta_schedule(
                    periods,
                    demand_values,
                    other_values,
                    initial_balance,
                    category,
                    eta_row_indices,
                    baseline_balances=baseline_balances,
                )
                if eta_row_indices and avtc_eta_lead_days(category) is None:
                    skipped_categories[category or "(空白)"] += 1
                elif any(any(values) for values in schedules.values()):
                    scheduled_groups += 1

                group_formula_updates, _ = _flexible_formula_cache_for_group(
                    values_ws,
                    formula_ws,
                    demand_row_indices,
                    eta_row_indices,
                    other_row_indices,
                    balance_row_indices,
                    period_columns,
                    demand_values,
                    other_values,
                    schedules,
                    values_wb,
                    sumif_cache,
                )
                formula_cache_updates.update(group_formula_updates)

                for row in eta_row_indices:
                    for col, _period in period_columns:
                        eta_updates[(row, col)] = None
                    schedule = schedules.get(row, [0.0] * len(periods))
                    for index, (col, _period) in enumerate(period_columns):
                        value = schedule[index] if index < len(schedule) else 0.0
                        if value:
                            eta_updates[(row, col)] = clean_number(value)

                    part_value = (
                        _cell_text(values_ws.cell(row, part_col).value)
                        if part_col is not None
                        else ""
                    ) or part_no
                    po_remain = numeric(values_ws.cell(row, po_col).value) if po_col else 0.0
                    model = (
                        _cell_text(values_ws.cell(row, model_col).value)
                        if model_col is not None
                        else ""
                    )
                    vendor = _cell_text(values_ws.cell(row, vendor_col).value) if vendor_col else ""
                    if part_value or po_remain or any(schedule):
                        eta_report_rows.append(
                            EtaReportRow(
                                model=model,
                                part_no=part_value,
                                po_remain=po_remain,
                                vendor=vendor,
                                eta=schedule,
                            )
                        )

                demand_rows += len(demand_row_indices)
                eta_rows += len(eta_row_indices)
                other_rows += len(other_row_indices)
                balance_rows += len(balance_row_indices)

            total_parts.update(template_parts)
            eta_updates_by_sheet[sheet_name] = eta_updates
            formula_cache_updates_by_sheet[sheet_name] = formula_cache_updates
            eta_reports[sheet_name] = (periods, eta_report_rows)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        _save_flexible_ctb_with_patched_eta(
            template_path,
            output_path,
            eta_updates_by_sheet,
            formula_cache_updates_by_sheet,
        )
        template_rows = max(
            values_wb[sheet_name].max_row
            for sheet_name in layouts
        )

        eta_info: dict[str, Any] = {
            "output": None,
            "rows": 0,
            "periods": 0,
            "sheets": (),
        }
        if eta_output_path is not None:
            if eta_progress_callback is not None:
                eta_progress_callback()
            eta_info = write_eta_reports(eta_output_path, eta_reports)
    finally:
        values_wb.close()
        formula_wb.close()

    return {
        "mode": "flexible-template",
        "parts": len(template_parts),
        "demand_rows": demand_rows,
        "eta_rows": eta_rows,
        "other_rows": other_rows,
        "balance_rows": balance_rows,
        "periods": total_periods,
        "template_rows": template_rows,
        "template_source": template_path,
        "template_sheet": ", ".join(layouts),
        "template_sheets": tuple(layouts),
        "periods_by_sheet": periods_by_sheet,
        "eta_periods": tuple(
            period
            for periods, _rows in eta_reports.values()
            for period in periods
        ),
        "eta_output": eta_info["output"],
        "eta_report_rows": eta_info["rows"],
        "eta_report_periods": eta_info["periods"],
        "eta_report_sheets": eta_info.get("sheets", ()),
        "scheduled_groups": scheduled_groups,
        "skipped_categories": dict(skipped_categories),
        "formula_cache_cells": sum(
            len(updates) for updates in formula_cache_updates_by_sheet.values()
        ),
        "layout": next(iter(layouts.values())),
        "output": output_path,
    }


def generate_avtc_ctb_from_template(
    template_path: Path,
    output_path: Path,
    eta_output_path: Path | None = None,
    *,
    eta_progress_callback: Callable[[], None] | None = None,
) -> dict:
    """Schedule a CTB workbook using its detected core layout."""
    date_errors = validate_avtc_ctb_date_order(template_path)
    if date_errors:
        raise SystemExit(
            "AVTC CTB 日期期間順序錯誤，請先修正輸入檔："
            + "；".join(date_errors)
        )
    if workbook_is_fixed_avtc_template(template_path):
        return _generate_fixed_avtc_ctb_from_template(
            template_path,
            output_path,
            eta_output_path,
            eta_progress_callback=eta_progress_callback,
        )
    if workbook_is_flexible_avtc_template(template_path):
        return _generate_flexible_avtc_ctb_from_template(
            template_path,
            output_path,
            eta_output_path,
            eta_progress_callback=eta_progress_callback,
        )
    raise SystemExit(
        "AVTC CTB 找不到可排程核心結構：需有 CTB 工作表、日期期間欄、類別欄，"
        "以及 Demand/ETA/Other/Balance 列。"
    )


def generate_ctb(
    dps_pp_path: Path,
    bom_path: Path,
    open_po_path: Path,
    over_shortage_path: Path,
    output_path: Path,
    eta_output_path: Path | None = None,
    template_path: Path | None = None,
    *,
    dps_cutoff_end: dt.date | None = None,
    default_eta_lead_days: int = ETA_LEAD_DAYS,
    eta_lead_days_by_supplier_site: Mapping[str, int] | None = None,
    eta_progress_callback: Callable[[], None] | None = None,
) -> dict:
    if template_path is None or not workbook_is_fixed_avtc_template(template_path):
        raise SystemExit(
            "AVTC CTB 找不到可用的 CTB 核心欄位，請確認日期期間、類別與"
            "Demand/ETA/Other/Balance 列都能被辨識。"
        )
    original_template_path = template_path
    with _temporary_ctb_source_view(
        bom_path,
        open_po_path,
        over_shortage_path,
        template_path,
    ) as (effective_bom_path, effective_open_po_path, effective_over_shortage_path, effective_template_path):
        periods, demand_by_parent = read_dps_pp(dps_pp_path)
        bom_rows = read_bom_rows(effective_bom_path, periods, demand_by_parent)
        shortage = read_over_shortage(effective_over_shortage_path)
        open_po = read_open_po(effective_open_po_path)
        parts_by_part, part_order = build_part_map(periods, bom_rows, shortage, open_po)
        assign_open_po_vendors(
            open_po,
            parts_by_part,
            _read_template_eta_vendor_by_site(effective_template_path),
        )
        parts = filter_ctb_parts(parts_by_part, part_order)

        wb = Workbook()
        stats = write_ctb_from_template(
            wb,
            effective_template_path,
            periods,
            parts_by_part,
            shortage,
            open_po,
            dps_cutoff_end=dps_cutoff_end,
            default_eta_lead_days=default_eta_lead_days,
            eta_lead_days_by_supplier_site=eta_lead_days_by_supplier_site,
        )
        eta_periods = stats.pop("eta_periods", periods)
        template_eta_rows = stats.pop("eta_report_rows", [])
        copy_dps_pp_sheet(wb, dps_pp_path)
        write_auxiliary_sheets(wb, periods, bom_rows, shortage, open_po)

        eta_info: dict[str, int | Path | None] = {"output": None, "rows": 0, "periods": 0}
        if eta_output_path is not None:
            if eta_progress_callback is not None:
                eta_progress_callback()
            eta_info = write_eta_report(eta_output_path, eta_periods, template_eta_rows)

        _enable_formula_recalculation(wb)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        unhide_workbook_columns(wb)
        _save_ctb_workbook_checked(wb, output_path)
    return {
        **stats,
        "dps_pp_source": dps_pp_path,
        "bom_source": bom_path,
        "open_po_source": open_po_path,
        "over_shortage_source": over_shortage_path,
        "template_source": original_template_path if stats.get("mode") == "template" else None,
        "eta_output": eta_info["output"],
        "eta_report_rows": eta_info["rows"],
        "eta_report_periods": eta_info["periods"],
        "bom_rows": len(bom_rows),
        "over_shortage_rows": len(shortage),
        "open_po_rows": len(open_po),
        "output": output_path,
    }
