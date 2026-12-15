from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from buyer_reports.ctb import generate_avtc_ctb_from_template


def _write_flexible_template(path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "CN CTB"
    worksheet.append(["Category", "Row Type", "Part number", dt.date(2026, 12, 12), dt.date(2026, 12, 19), dt.date(2026, 12, 26)])
    worksheet.append([None, None, None, None, None, None])
    worksheet.append(["SET", "Demand", "P-1", 0, 0, 50])
    worksheet.append(["SET", "ETA", "P-1", 0, 0, 0])
    worksheet.append(["SET", "Other", "P-1", 0, 0, 0])
    worksheet.append(["SET", "Balance", "P-1", 100, 0, -50])
    workbook.save(path)
    workbook.close()


def _write_fixed_template(path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "CTB"
    for col, date in enumerate(
        (dt.date(2026, 12, 12), dt.date(2026, 12, 19), dt.date(2027, 1, 2)),
        start=17,
    ):
        worksheet.cell(1, col).value = "Dec"
        worksheet.cell(2, col).value = f"WK{50 + col - 17}"
        worksheet.cell(3, col).value = date.strftime("%a")
        worksheet.cell(4, col).value = date
    worksheet.cell(4, 2).value = "Model"
    worksheet.cell(4, 3).value = "Item"
    worksheet.cell(4, 5).value = "SMT/SET/JIT"
    worksheet.cell(4, 7).value = "MOQ"
    worksheet.cell(4, 16).value = "ETA"
    for row, row_type in enumerate(("Demand", "ETA", "Other", "Balance"), start=5):
        worksheet.cell(row, 2).value = "Model-1"
        worksheet.cell(row, 3).value = "P-1"
        worksheet.cell(row, 4).value = "SITE-1"
        worksheet.cell(row, 5).value = "SET"
        worksheet.cell(row, 10).value = "Vendor-1"
        worksheet.cell(row, 16).value = row_type
    worksheet.cell(5, 19).value = 100
    worksheet.cell(8, 13).value = 0
    worksheet.cell(8, 17).value = "=SUM(Q5:Q7)"
    for sheet_name in ("BOM1", "over shortage", "open po", "DPS", "PP", "DPS+PP"):
        workbook.create_sheet(sheet_name)
    workbook.save(path)
    workbook.close()


class AvtcCtbGenerationTests(unittest.TestCase):
    def test_flexible_template_schedules_eta_and_writes_eta_report(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "alternate CTB.xlsx"
            output = root / "CTB.xlsx"
            eta_output = root / "ETA.xlsx"
            _write_flexible_template(source)

            result = generate_avtc_ctb_from_template(source, output, eta_output)

            workbook = load_workbook(output, data_only=True, read_only=True)
            try:
                self.assertEqual(workbook["CN CTB"].cell(4, 4).value, 50)
            finally:
                workbook.close()
            eta_workbook = load_workbook(eta_output, data_only=True, read_only=True)
            try:
                self.assertEqual(eta_workbook["CN CTB"].cell(5, 5).value, 50)
            finally:
                eta_workbook.close()

        self.assertEqual(result["mode"], "flexible-template")
        self.assertEqual(result["scheduled_groups"], 1)
        self.assertEqual(result["eta_report_rows"], 1)

    def test_fixed_template_schedules_eta_and_preserves_support_sheets(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "fixed CTB.xlsx"
            output = root / "CTB-output.xlsx"
            eta_output = root / "ETA.xlsx"
            _write_fixed_template(source)

            result = generate_avtc_ctb_from_template(source, output, eta_output)

            workbook = load_workbook(output, data_only=True, read_only=True)
            try:
                self.assertEqual(workbook["CTB"].cell(6, 18).value, 100)
                for sheet_name in ("BOM1", "over shortage", "open po", "DPS", "PP", "DPS+PP"):
                    self.assertIn(sheet_name, workbook.sheetnames)
            finally:
                workbook.close()

            eta_workbook = load_workbook(eta_output, data_only=True, read_only=True)
            try:
                self.assertIn("Sheet1", eta_workbook.sheetnames)
                self.assertEqual(eta_workbook["Sheet1"].cell(5, 6).value, 100)
            finally:
                eta_workbook.close()

        self.assertEqual(result["mode"], "template-only")
        self.assertEqual(result["eta_report_rows"], 1)


if __name__ == "__main__":
    unittest.main()
