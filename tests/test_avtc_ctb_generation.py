from __future__ import annotations

import datetime as dt
import os
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from buyer_reports.ctb import (
    find_optional_ctb_template_workbook,
    generate_avtc_ctb_from_template,
)


def _write_flexible_template(path: Path) -> None:
    """建立含 Demand、ETA、Other、Balance 的最小彈性版型測試檔。"""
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


def _populate_flexible_sheet(
    worksheet,
    *,
    category: str,
    part_no: str,
    hidden_columns: tuple[int, ...] = (),
) -> None:
    """在工作表填入一組彈性 CTB 資料，並可指定隱藏歷史週期欄。"""
    dates = (dt.date(2026, 12, 12), dt.date(2026, 12, 19), dt.date(2026, 12, 26))
    worksheet.append(["SMT/SET/JIT", "Row Type", "Part number", *dates])
    worksheet.append([None, None, None, None, None, None])
    worksheet.append([category, "Demand", part_no, 0, 0, 50])
    worksheet.append([category, "ETA", part_no, 7, 8, 9])
    worksheet.append([category, "Other", part_no, 0, 0, 0])
    worksheet.append([category, "Balance", part_no, 100, 0, -50])
    for column in hidden_columns:
        worksheet.column_dimensions[worksheet.cell(1, column).column_letter].hidden = True


def _write_fixed_template(path: Path) -> None:
    """建立固定欄位 CTB 範本，並加入產檔時需保留的支援工作表。"""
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
        """確認彈性版型會依短缺排 ETA，並產生對應的 ETA 報表。"""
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
        """確認固定版型會排入 ETA、保留支援工作表並產生 ETA 報表。"""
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

    def test_flexible_template_handles_hidden_history_multiple_sheets_and_unknown_category(self) -> None:
        """確認多工作表彈性版型會保留隱藏歷史、略過無效表及不支援類別。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "multi CTB.xlsx"
            output = root / "CTB.xlsx"
            eta_output = root / "ETA.xlsx"
            workbook = Workbook()
            east = workbook.active
            east.title = "East CTB"
            _populate_flexible_sheet(east, category="SET", part_no="P-EAST", hidden_columns=(4,))
            west = workbook.create_sheet("West CTB")
            _populate_flexible_sheet(west, category="JIT", part_no="P-WEST")
            unknown = workbook.create_sheet("Unknown CTB")
            _populate_flexible_sheet(unknown, category="Obsolete", part_no="P-UNKNOWN")
            # A CTB-named sheet with no scheduling core should be ignored when
            # other valid CTB sheets exist in the same workbook.
            workbook.create_sheet("Notes CTB").append(["Notes only"])
            workbook.save(source)
            workbook.close()

            result = generate_avtc_ctb_from_template(source, output, eta_output)

            generated = load_workbook(output, data_only=True, read_only=True)
            try:
                east_sheet = generated["East CTB"]
                self.assertEqual(east_sheet.cell(4, 4).value, 7)  # hidden history stays intact
                self.assertEqual(east_sheet.cell(4, 5).value, 50)
                self.assertIsNone(east_sheet.cell(4, 6).value)
                self.assertEqual(generated["West CTB"].cell(4, 5).value, 50)
                self.assertIsNone(generated["Unknown CTB"].cell(4, 5).value)
            finally:
                generated.close()

            eta = load_workbook(eta_output, data_only=True, read_only=True)
            try:
                self.assertEqual(set(eta.sheetnames), {"East CTB", "West CTB", "Unknown CTB"})
                self.assertEqual(eta["East CTB"].cell(5, 5).value, 50)
                self.assertEqual(eta["West CTB"].cell(5, 6).value, 50)
            finally:
                eta.close()

        self.assertEqual(result["template_sheets"], ("East CTB", "West CTB", "Unknown CTB"))
        self.assertEqual(result["periods_by_sheet"], {"East CTB": 2, "West CTB": 3, "Unknown CTB": 3})
        self.assertEqual(result["scheduled_groups"], 2)
        self.assertEqual(result["skipped_categories"], {"Obsolete": 1})
        self.assertEqual(result["eta_report_sheets"], ("East CTB", "West CTB", "Unknown CTB"))

    def test_generator_rejects_reversed_date_periods_before_writing_output(self) -> None:
        """確認日期週期倒序時會報錯，且不留下產出的 CTB 檔案。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "reversed CTB.xlsx"
            output = root / "CTB.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CN CTB"
            dates = (dt.date(2026, 12, 19), dt.date(2026, 12, 12), dt.date(2026, 12, 26))
            worksheet.append(["Category", "Row Type", "Part number", *dates])
            worksheet.append([None, None, None, None, None, None])
            for row_type in ("Demand", "ETA", "Other", "Balance"):
                worksheet.append(["SET", row_type, "P-1", 0, 0, 0])
            workbook.save(source)
            workbook.close()

            with self.assertRaisesRegex(SystemExit, "日期期間順序錯誤"):
                generate_avtc_ctb_from_template(source, output)

            self.assertFalse(output.exists())

    def test_flexible_template_recalculates_sumif_demand_and_balance_formula_caches(self) -> None:
        """確認彈性版型會重算 SUMIF 需求與 Balance 快取，同時保留原公式。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "formula CTB.xlsx"
            output = root / "CTB.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CN CTB"
            dates = (dt.date(2026, 12, 12), dt.date(2026, 12, 19), dt.date(2026, 12, 26))
            worksheet.append(["SMT/SET/JIT", "Row Type", "Part number", *dates])
            worksheet.append([None, None, None, None, None, None])
            worksheet.append([
                "SET", "Demand", "P-1",
                "=SUMIF('DemandData'!$A:$A,$C:$C,'DemandData'!$B:$B)",
                "=SUMIF('DemandData'!$A:$A,$C:$C,'DemandData'!$C:$C)",
                "=SUMIF('DemandData'!$A:$A,$C:$C,'DemandData'!$D:$D)",
            ])
            worksheet.append(["SET", "ETA", "P-1", 0, 0, 0])
            worksheet.append(["SET", "Other", "P-1", 0, 0, 0])
            worksheet.append(["SET", "Balance", "P-1", 0, "=D6+D4+D5-E3", "=E6+E4+E5-F3"])
            demand = workbook.create_sheet("DemandData")
            demand.append(["Part No", "WK1", "WK2", "WK3"])
            demand.append(["P-1", 0, 0, 25])
            demand.append(["P-1", 0, 0, 25])
            workbook.save(source)
            workbook.close()

            result = generate_avtc_ctb_from_template(source, output)

            recalculated = load_workbook(output, data_only=True, read_only=True)
            try:
                sheet = recalculated["CN CTB"]
                self.assertEqual(sheet.cell(3, 6).value, 50)
                self.assertEqual(sheet.cell(4, 4).value, 50)
                self.assertEqual(sheet.cell(6, 6).value, 0)
            finally:
                recalculated.close()

            formulas = load_workbook(output, data_only=False, read_only=True)
            try:
                self.assertEqual(formulas["CN CTB"].cell(6, 6).value, "=E6+E4+E5-F3")
            finally:
                formulas.close()

        self.assertEqual(result["formula_cache_cells"], 5)
        self.assertEqual(result["scheduled_groups"], 1)

    def test_template_discovery_ignores_lock_and_non_ctb_workbooks(self) -> None:
        """確認範本搜尋會排除 Excel 鎖定檔和非 CTB 檔，找不到時回傳空值。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            valid = root / "customer CTB.xlsx"
            unrelated = root / "customer report.xlsx"
            lock = root / "~$locked CTB.xlsx"
            _write_flexible_template(valid)
            _write_flexible_template(unrelated)
            _write_flexible_template(lock)
            os.utime(valid, (1_700_000_000, 1_700_000_000))
            os.utime(lock, (1_700_000_100, 1_700_000_100))

            self.assertEqual(find_optional_ctb_template_workbook(root), valid)
            self.assertIsNone(find_optional_ctb_template_workbook(root / "empty"))


if __name__ == "__main__":
    unittest.main()
