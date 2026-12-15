from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from buyer_reports.dps import (
    build_dps_rows,
    combine_dps_data,
    find_dps_header,
    read_dps_data,
    trim_trailing_zero_dates,
)


def _write_dps(path: Path, rows: list[tuple[object, object, object, object, object]]) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "DPS Data"
    worksheet.append(["Generated sample"])
    worksheet.append([None])
    worksheet.append([
        "Line",
        "W/O",
        "AVTC P/N",
        dt.date(2026, 6, 1),
        dt.date(2026, 6, 1),
        dt.date(2026, 6, 8),
        dt.date(2026, 6, 8),
    ])
    for line, work_order, part, day_qty, night_qty in rows:
        worksheet.append([line, work_order, part, day_qty, night_qty, 0, 0])
    workbook.save(path)
    workbook.close()


class DpsReaderTests(unittest.TestCase):
    def test_reads_date_columns_sums_shifts_and_drops_zero_rows(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "DPS-sample.xlsx"
            _write_dps(
                source,
                [
                    (1, "WO-1", "P-1", 2, 3),
                    (2, "WO-2", "P-2*", 4, 5),
                    (3, "WO-3", "ZERO", 0, 0),
                ],
            )

            data = read_dps_data(source, drop_zero_total_rows=True)

        self.assertEqual(data["header_row"], 3)
        self.assertEqual(data["part_number_header"], "AVTC P/N")
        self.assertEqual(data["date_columns"], 4)
        self.assertEqual(data["dates"], 2)
        self.assertEqual(data["aggregate"]["P-1"][dt.date(2026, 6, 1)], 5)
        self.assertNotIn("P-2*", data["aggregate"])
        self.assertEqual(data["excluded"], {"P-2*": 9.0})
        self.assertEqual(data["dropped_zero_rows"][0]["part_number"], "ZERO")

    def test_can_include_star_parts_and_treat_zero_rows_as_valid(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "DPS-sample.xlsx"
            _write_dps(source, [(1, "WO-1", "P-1*", 2, 0)])

            data = read_dps_data(source, include_star_parts=True)

        self.assertIn("P-1*", data["aggregate"])
        self.assertEqual(data["excluded"], {})
        self.assertEqual(data["dropped_zero_rows"], [])

    def test_header_finder_accepts_configured_part_number_alias(self) -> None:
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.append(["Line", "W/O", "Part No"])

        self.assertEqual(find_dps_header(worksheet, ("Part No",)), (1, 3, "Part No"))
        workbook.close()

    def test_missing_header_reports_an_actionable_error(self) -> None:
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "DPS Data"
        worksheet.append(["Item", "Quantity"])

        with self.assertRaisesRegex(SystemExit, "找不到含有 Line、W/O"):
            find_dps_header(worksheet)
        workbook.close()


class DpsCombinationTests(unittest.TestCase):
    def test_combines_same_part_across_files_and_buckets_tail_dates(self) -> None:
        first_date = dt.date(2026, 6, 1)
        second_date = dt.date(2026, 6, 8)
        third_date = dt.date(2026, 6, 15)
        combined = combine_dps_data([
            {
                "source": Path("first.xlsx"),
                "aggregate": {"P-1": {first_date: 2, second_date: 4}},
                "label_is_numeric": {"P-1": False},
                "all_dates": [first_date, second_date],
                "date_columns": 3,
                "text_cells": 0,
                "excluded": {},
            },
            {
                "source": Path("second.xlsx"),
                "aggregate": {"P-1": {second_date: 5, third_date: 7}},
                "label_is_numeric": {"P-1": False},
                "all_dates": [second_date, third_date],
                "date_columns": 4,
                "text_cells": 1,
                "excluded": {},
            },
        ])

        output_dates, rows = build_dps_rows(
            combined["aggregate"],
            combined["label_is_numeric"],
            combined["all_dates"],
            tail_cutoff=second_date,
        )

        self.assertEqual(combined["aggregate"]["P-1"][second_date], 9)
        self.assertEqual(output_dates, [first_date, second_date])
        self.assertEqual(rows[0][2], {first_date: 2.0, second_date: 16.0})
        self.assertEqual(combined["date_columns"], 7)
        self.assertEqual(combined["text_cells"], 1)

    def test_trims_only_dates_after_the_last_nonzero_bucket(self) -> None:
        dates = [dt.date(2026, 1, day) for day in (1, 8, 15)]
        rows = [("P-1", False, {dates[0]: 2, dates[1]: 0, dates[2]: 0})]

        kept, trimmed = trim_trailing_zero_dates(dates, rows)

        self.assertEqual(kept, dates[:1])
        self.assertEqual(trimmed, dates[1:])
        self.assertEqual(trim_trailing_zero_dates(dates, []), (dates, []))


if __name__ == "__main__":
    unittest.main()
