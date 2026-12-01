import datetime as dt
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from buyer_reports.ctb_models import Period
from buyer_reports.eta import EtaReportRow, write_eta_reports


class EtaReportTests(unittest.TestCase):
    def test_ctb_sheets_get_separate_eta_worksheets(self) -> None:
        periods = [
            Period(
                label="2026-11-28",
                start=dt.date(2026, 11, 28),
                header1="Nov",
                header2="WK49",
                header3="Sat",
                header4="2026-11-28",
                source_col=1,
            )
        ]
        row = EtaReportRow(
            model="Model",
            part_no="PART-1",
            po_remain=10,
            vendor="Vendor",
            eta=[25],
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "ETA.xlsx"
            result = write_eta_reports(
                output_path,
                {
                    "CN CTB ": (periods, [row]),
                    "VN CTB ": (periods, [row]),
                },
            )
            workbook = load_workbook(output_path, read_only=True, data_only=True)
            try:
                self.assertEqual(workbook.sheetnames, ["CN CTB", "VN CTB"])
                self.assertEqual(workbook["CN CTB"]["E5"].value, 25)
                self.assertEqual(workbook["VN CTB"]["E5"].value, 25)
            finally:
                workbook.close()

        self.assertEqual(result["sheets"], ("CN CTB", "VN CTB"))


if __name__ == "__main__":
    unittest.main()
