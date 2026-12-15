from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from collections import defaultdict
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from buyer_reports.dps_pp import (
    add_buyer_weeks,
    build_dps_buckets,
    build_output_rows,
    buyer_week_for_date,
    buyer_week_range,
    dps_pp_base_date_for_run_date,
    duplicate_display_rows,
    read_bom_map,
    read_dps_sources,
    select_pp_periods,
    write_dps_pp_workbook,
)


class BuyerWeekTests(unittest.TestCase):
    def test_buyer_week_runs_saturday_through_friday_and_friday_rolls_forward(self) -> None:
        friday = dt.date(2026, 12, 18)
        saturday = friday + dt.timedelta(days=1)

        self.assertEqual(dps_pp_base_date_for_run_date(friday), saturday)
        self.assertEqual(dps_pp_base_date_for_run_date(dt.date(2026, 12, 17)), dt.date(2026, 12, 17))
        start, end = buyer_week_range(*buyer_week_for_date(saturday))
        self.assertEqual(start, saturday)
        self.assertEqual(end, saturday + dt.timedelta(days=6))
        self.assertEqual(buyer_week_for_date(end), buyer_week_for_date(start))

    def test_adding_weeks_crosses_year_boundary(self) -> None:
        year, week = buyer_week_for_date(dt.date(2026, 12, 26))
        next_year, next_week = add_buyer_weeks(year, week, 1)
        self.assertEqual(buyer_week_range(next_year, next_week)[0], dt.date(2027, 1, 2))


class DpsPpMergeTests(unittest.TestCase):
    def test_late_dps_values_are_merged_or_dropped_at_cutoff(self) -> None:
        cutoff = dt.date(2026, 6, 12)
        source = {
            "all_dates": [dt.date(2026, 6, 5), cutoff, dt.date(2026, 6, 19)],
            "aggregate": {"P-1": {
                dt.date(2026, 6, 5): 2,
                cutoff: 3,
                dt.date(2026, 6, 19): 7,
            }},
        }

        dates, merged, late_total = build_dps_buckets(source, cutoff, "merge_to_cutoff")
        _drop_dates, dropped, dropped_late_total = build_dps_buckets(source, cutoff, "drop")

        self.assertEqual(dates, [dt.date(2026, 6, 5), cutoff])
        self.assertEqual(merged["P-1"][cutoff], 10)
        self.assertEqual(late_total, 7)
        self.assertEqual(dropped["P-1"][cutoff], 3)
        self.assertEqual(dropped_late_total, 7)

    def test_read_dps_sources_obeys_first_valid_and_merge_all_modes(self) -> None:
        source_data = {
            "aggregate": {"P-1": {dt.date(2026, 6, 1): 1}},
            "label_is_numeric": {"P-1": False},
            "all_dates": [dt.date(2026, 6, 1)],
            "date_columns": 2,
            "text_cells": 0,
            "excluded": {},
            "dropped_zero_rows": [],
        }
        with patch("buyer_reports.dps_pp.read_dps_data", side_effect=[source_data, source_data]) as read:
            first, skipped = read_dps_sources(
                [Path("one.xlsx"), Path("two.xlsx")],
                "first_valid",
                False,
                ("DPS",),
                ("AVTC P/N",),
            )
        self.assertEqual(len(first["sources"]), 1)
        self.assertEqual(skipped, [])
        self.assertEqual(read.call_count, 1)

        with patch("buyer_reports.dps_pp.read_dps_data", side_effect=[source_data, source_data]):
            merged, _skipped = read_dps_sources(
                [Path("one.xlsx"), Path("two.xlsx")],
                "merge_all",
                False,
                ("DPS",),
                ("AVTC P/N",),
            )
        self.assertEqual(len(merged["sources"]), 2)
        self.assertEqual(merged["aggregate"]["P-1"][dt.date(2026, 6, 1)], 2)

    def test_pp_cutoff_and_bom_mapping_feed_output_rows(self) -> None:
        cutoff = dt.date(2026, 6, 12)
        pp_periods = select_pp_periods(
            {"base_year": "26", "periods": ["WK24", "Jul26FCST"]},
            cutoff,
        )
        self.assertEqual([period["label"] for period in pp_periods], ["Jul26FCST"])

        with tempfile.TemporaryDirectory() as temp_dir:
            bom_path = Path(temp_dir) / "BOM.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "BOM1"
            worksheet.cell(1, 2).value = "P-1"
            worksheet.cell(1, 8).value = "Vendor-1"
            workbook.save(bom_path)
            workbook.close()
            bom, found = read_bom_map([bom_path])

        dps_values = defaultdict(dict, {"P-1": {cutoff: 3}, "P-2": {cutoff: 4}})
        pp_data = {
            "source_order": ["P-1"],
            "source_part_by_key": {"P-1": "P-1"},
            "display_part_by_key": {"P-1": "P-1 DISPLAY"},
            "aggregate": {"P-1": {"Jul26FCST": 5}},
        }
        rows = build_output_rows(
            {"label_is_numeric": {"P-1": False, "P-2": False}},
            dps_values,
            [cutoff],
            pp_data,
            pp_periods,
            bom,
        )

        self.assertTrue(found)
        self.assertEqual(bom, {"P-1": "Vendor-1"})
        self.assertEqual(rows, [["P-1 DISPLAY", 3, 5, 8, "Vendor-1"], ["P-2", 4, 0, 4, ""]])
        self.assertEqual(duplicate_display_rows([["P-1"], [" p-1 "]]), 1)

    def test_writes_dps_pp_output_values_and_headers(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            output = Path(temp_dir) / "DPS+PP.xlsx"
            write_dps_pp_workbook(
                output,
                [dt.date(2026, 6, 6)],
                [],
                [["P-1", 7, 7, "Vendor"]],
            )
            workbook = load_workbook(output, data_only=True, read_only=True)
            try:
                worksheet = workbook["DPS+PP"]
                self.assertEqual(worksheet.cell(4, 1).value, "成品料号")
                self.assertEqual(worksheet.cell(4, 2).value, "2026-06-06")
                self.assertEqual(worksheet.cell(4, 3).value, "total")
                self.assertEqual(worksheet.cell(5, 1).value, "P-1")
                self.assertEqual(worksheet.cell(5, 2).value, 7)
                self.assertEqual(worksheet.cell(5, 4).value, "Vendor")
            finally:
                workbook.close()


if __name__ == "__main__":
    unittest.main()
