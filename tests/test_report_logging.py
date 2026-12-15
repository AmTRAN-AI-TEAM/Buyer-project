from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from buyer_reports.report_logging import (
    log_dropped_zero_dps_rows,
    log_path_label,
    log_trimmed_trailing_zero_dates,
    resolve_dps_tail_cutoff,
    resolve_dps_tail_cutoff_for_paths,
)


def _write_dps_with_tidy_sheet(path: Path) -> None:
    workbook = Workbook()
    source = workbook.active
    source.title = "DPS Data"
    source.append(["Line", "W/O", "AVTC P/N", dt.date(2026, 6, 1), dt.date(2026, 6, 1), dt.date(2026, 6, 8), dt.date(2026, 6, 8)])
    source.append([1, "WO", "P-1", 1, 0, 0, 0])
    tidy = workbook.create_sheet("DPS整理後")
    tidy.append(["Line", "W/O", "AVTC P/N", dt.date(2026, 6, 1)])
    workbook.save(path)
    workbook.close()


class ReportLoggingTests(unittest.TestCase):
    def test_resolves_auto_tail_cutoff_from_existing_tidy_sheet(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "DPS.xlsx"
            _write_dps_with_tidy_sheet(source)

            cutoff = resolve_dps_tail_cutoff(source, "auto")

        self.assertEqual(cutoff, dt.date(2026, 6, 1))
        self.assertIsNone(resolve_dps_tail_cutoff(Path("unused.xlsx"), "none"))

    def test_resolves_earliest_auto_cutoff_and_warns_on_disagreement(self) -> None:
        paths = [Path("one.xlsx"), Path("two.xlsx")]
        with (
            patch("buyer_reports.report_logging.resolve_dps_tail_cutoff", side_effect=[
                dt.date(2026, 6, 8), dt.date(2026, 6, 1),
            ]),
            patch("buyer_reports.report_logging.warn") as warn,
        ):
            cutoff = resolve_dps_tail_cutoff_for_paths(
                paths,
                type("Args", (), {"dps_tail_cutoff": "auto"})(),
            )

        self.assertEqual(cutoff, dt.date(2026, 6, 1))
        warn.assert_called_once()

    def test_log_helpers_format_paths_and_bound_long_row_lists(self) -> None:
        paths = [Path("one.xlsx"), Path("two.xlsx")]
        dates = [dt.date(2026, 6, day) for day in (1, 8, 15)]
        rows = [
            {"source": Path("DPS.xlsx"), "row": row, "part_number": f"P-{row}"}
            for row in range(1, 22)
        ]
        with patch("buyer_reports.report_logging.log") as log:
            log_dropped_zero_dps_rows(rows)
            log_trimmed_trailing_zero_dates(dates, "DPS")

        self.assertEqual(log_path_label(paths), "one.xlsx、two.xlsx")
        messages = [call.args[0] for call in log.call_args_list]
        self.assertTrue(any("已略過 0 數量 DPS 列：21 列" in message for message in messages))
        self.assertTrue(any("其餘 1 列省略" in message for message in messages))
        self.assertTrue(any("2026-06-01 ~ 2026-06-15" in message for message in messages))


if __name__ == "__main__":
    unittest.main()
