from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from buyer_reports.ctb import build_parts
from buyer_reports.ctb_components.sources import (
    read_bom_rows,
    read_dps_pp,
    read_open_po,
    read_over_shortage,
)
from buyer_reports.ctb_models import BomRow, OpenPoRecord, Period, ShortageRecord


class CtbSourceReaderTests(unittest.TestCase):
    def test_reads_dps_pp_periods_and_combines_duplicate_parent_rows(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "DPS+PP.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "DPS+PP"
            worksheet.append(["Part", "Jun", "Jun", None])
            worksheet.append(["Part", "WK23", "WK24", None])
            worksheet.append(["Part", "Fri", "Sat", None])
            worksheet.append(["成品料號", dt.date(2026, 6, 5), dt.date(2026, 6, 6), "total"])
            worksheet.append(["PARENT", 2, 3, 5])
            worksheet.append(["PARENT", 4, 1, 5])
            worksheet.append([None, 100, 100, 200])
            workbook.save(source)
            workbook.close()

            periods, demand = read_dps_pp(source)

        self.assertEqual([period.start for period in periods], [dt.date(2026, 6, 5), dt.date(2026, 6, 6)])
        self.assertEqual([period.source_col for period in periods], [2, 3])
        self.assertEqual(demand, {"PARENT": [6.0, 4.0]})

    def test_reads_bom_demand_and_ignores_blank_or_zero_use_rows(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "BOM.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "BOM1"
            worksheet.append(["Model", "Parent P/N", "Child P/N", "USE", "Vendor", "Remark"])
            worksheet.append(["MODEL-A", "PARENT", "CHILD-1", 2, "Vendor-A", "primary"])
            worksheet.append(["MODEL-A", "PARENT", "CHILD-2", 0, "Vendor-B", "ignored"])
            worksheet.append(["MODEL-B", None, "CHILD-3", 1, "Vendor-C", "orphan"])
            workbook.save(source)
            workbook.close()

            periods = [
                Period("WK1", dt.date(2026, 1, 3), "", "WK1", "", "", 2),
                Period("WK2", dt.date(2026, 1, 10), "", "WK2", "", "", 3),
            ]
            rows = read_bom_rows(source, periods, {"PARENT": [3, 4]})

        self.assertEqual(len(rows), 1)
        self.assertEqual((rows[0].parent, rows[0].child, rows[0].use), ("PARENT", "CHILD-1", 2))
        self.assertEqual(rows[0].demand, [6, 8])
        self.assertEqual(rows[0].vendor, "Vendor-A")

    def test_merges_duplicate_shortage_rows_and_keeps_first_text_metadata(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "shortage.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "over shortage"
            worksheet.append(["Part No", "Description", "Buyer", "Planner", "LT", "PO_REMAIN", "OVER SHORTAGE", "HLD", "BOR MM", "Overshortage1"])
            worksheet.append(["P-1", "first description", "buyer-a", "planner-a", "7", 1, 2, 3, 4, 5])
            worksheet.append(["P-1", "second description", "buyer-b", "planner-b", "9", 6, 7, 8, 9, 10])
            workbook.save(source)
            workbook.close()

            records = read_over_shortage(source)

        record = records["P-1"]
        self.assertEqual(record.description, "first description")
        self.assertEqual(record.buyer, "buyer-a")
        self.assertEqual(record.po_remain, 7)
        self.assertEqual(record.over_shortage, 9)
        self.assertEqual(record.hld, 11)
        self.assertEqual(record.bor_mm, 13)
        self.assertEqual(record.overshortage1, 15)

    def test_open_po_supports_header_aliases_and_derives_key_when_absent(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "open-po.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "open po"
            worksheet.append(["Part No.", "Qty UnRCV", "Supplier", "Trading Vendor", "Need By Date"])
            worksheet.append(["P-1", 8, "SUP-1", "SITE-1", "2026-06-18"])
            worksheet.append(["P-2", 0, "SUP-2", "SITE-2", "2026/06/19"])
            workbook.save(source)
            workbook.close()

            records = read_open_po(source)

        self.assertEqual(len(records), 1)
        self.assertEqual(records[0].key, "P-1SITE-1")
        self.assertEqual(records[0].item, "P-1")
        self.assertEqual(records[0].supplier, "SUP-1")
        self.assertEqual(records[0].supplier_site, "SITE-1")
        self.assertEqual(records[0].quantity_due, 8)
        self.assertEqual(records[0].need_by_date, dt.date(2026, 6, 18))

    def test_build_parts_aggregates_bom_and_filters_unused_materials(self) -> None:
        periods = [Period("WK1", dt.date(2026, 1, 3), "", "", "", "", 14)]
        bom = [
            # Same child under two parents contributes to one CTB part.
            BomRow(
                source_row=2, category="MODEL-A", parent="PARENT-A", child="CHILD", use=2,
                remark="", vendor="Vendor-A", demand=[6],
            ),
            BomRow(
                source_row=3, category="MODEL-B", parent="PARENT-B", child="CHILD", use=1,
                remark="", vendor="Vendor-B", demand=[4],
            ),
            BomRow(
                source_row=4, category="MODEL-C", parent="PARENT-C", child="UNUSED", use=1,
                remark="", vendor="Vendor-C", demand=[0],
            ),
        ]
        open_po = [OpenPoRecord(5, "CHILD-SITE", "CHILD", "SUP", "SITE", 2, None)]
        shortage = {"SHORT": ShortageRecord("SHORT", over_shortage=3)}

        parts = build_parts(periods, bom, shortage, open_po)

        self.assertEqual([part.part for part in parts], ["CHILD", "SHORT"])
        self.assertEqual(parts[0].demand, [10])
        self.assertEqual(parts[0].vendor, "Vendor-A+Vendor-B")
        self.assertEqual(parts[1].shortage.over_shortage, 3)


if __name__ == "__main__":
    unittest.main()
