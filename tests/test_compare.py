from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from buyer_reports.compare import _load_grid, compare


def _write_compare_book(path: Path, sheet_name: str, rows: list[tuple[str, float, float]]) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = sheet_name
    worksheet.append(["Part", dt.date(2026, 6, 1), "WK23", "Total"])
    for part, day_qty, week_qty in rows:
        worksheet.append([part, day_qty, week_qty, day_qty + week_qty])
    workbook.save(path)
    workbook.close()


class WorkbookCompareTests(unittest.TestCase):
    def test_load_grid_ignores_totals_and_normalizes_date_labels(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "report.xlsx"
            _write_compare_book(source, "DPS整理後", [(" P-1 ", 5, 2)])

            grid = _load_grid(source, ("missing", "DPS整理後"), key_col=1, first_data_col=2)

        self.assertEqual(grid, {"P-1": {"6/1": 5.0, "WK23": 2.0}})

    def test_compare_reports_missing_rows_and_value_differences(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            manual = Path(temp_dir) / "manual.xlsx"
            generated = Path(temp_dir) / "generated.xlsx"
            _write_compare_book(manual, "DPS整理後", [("P-1", 5, 3), ("ONLY-MANUAL", 1, 0)])
            _write_compare_book(generated, "DPS整理後", [("P-1", 5, 2), ("ONLY-GENERATED", 0, 4)])
            messages = []
            with patch("buyer_reports.compare.log", side_effect=messages.append):
                compare(
                    "DPS",
                    manual,
                    "DPS整理後",
                    generated,
                    "DPS整理後",
                    key_col=1,
                    first_data_col_manual=2,
                    first_data_col_generated=2,
                )

        joined = "\n".join(messages)
        self.assertIn("人工版漏記", joined)
        self.assertIn("ONLY-GENERATED", joined)
        self.assertIn("人工版多出", joined)
        self.assertIn("ONLY-MANUAL", joined)
        self.assertIn("P-1 | WK23 | 人工=3 原始=2", joined)

    def test_missing_sheet_returns_none(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "report.xlsx"
            _write_compare_book(source, "Other", [])
            self.assertIsNone(_load_grid(source, "Missing", key_col=1, first_data_col=2))


if __name__ == "__main__":
    unittest.main()
