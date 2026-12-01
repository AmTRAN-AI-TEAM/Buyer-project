from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from buyer_reports.ctb import validate_avtc_ctb_date_order
from buyer_reports.source_check import check_sources


def _write_ctb(path: Path, dates: list[dt.date]) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "CN CTB"
    worksheet.cell(4, 2).value = "SMT/SET/JIT"
    worksheet.cell(4, 5).value = "Item"
    worksheet.cell(4, 16).value = "Row Type"
    for offset, value in enumerate(dates, start=17):
        worksheet.cell(4, offset).value = value
    for row, row_type in enumerate(("Demand", "ETA", "Other", "Balance"), start=5):
        worksheet.cell(row, 2).value = "SET"
        worksheet.cell(row, 5).value = "PART-1"
        worksheet.cell(row, 16).value = row_type
    workbook.save(path)
    workbook.close()


class CtbDateOrderCheckTests(unittest.TestCase):
    def test_valid_cross_year_periods_are_allowed(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "sample CTB.xlsx"
            _write_ctb(
                path,
                [dt.date(2026, 12, 31), dt.date(2027, 1, 1), dt.date(2027, 1, 2)],
            )

            self.assertEqual(validate_avtc_ctb_date_order(path), ())

    def test_date_regression_blocks_gui_source_check(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            input_root = Path(temp_dir) / "input"
            folder = input_root / "AVTC" / "CTB"
            folder.mkdir(parents=True)
            path = folder / "sample CTB.xlsx"
            _write_ctb(
                path,
                [dt.date(2027, 2, 27), dt.date(2026, 3, 1), dt.date(2026, 3, 8)],
            )

            errors = validate_avtc_ctb_date_order(path)
            checks = check_sources("AVTC", "ctb", input_root)

            self.assertEqual(len(errors), 1)
            self.assertIn("Q=2027-02-27", errors[0])
            self.assertIn("R=2026-03-01", errors[0])
            self.assertEqual(checks[0].status, "error")
            self.assertTrue(checks[0].blocks_run)
            self.assertIn("日期期間順序錯誤", checks[0].detail)


if __name__ == "__main__":
    unittest.main()
