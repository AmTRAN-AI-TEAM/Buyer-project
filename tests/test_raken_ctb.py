from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from buyer_reports.source_check import SourceCheck, check_sources
from buyer_reports.runner import _ctb_eta_column_label
from buyer_reports.raken_ctb import (
    _RakenRow,
    _groups,
    _round_allocations,
    generate_raken_ctb,
    normalize_vendor_code,
    read_raken_ctb_layout,
    read_raken_ctb_vendor_codes,
)


class RakenCtbTests(unittest.TestCase):
    def test_raken_settings_column_is_named_vender_code(self) -> None:
        """確認 RAKEN 的設定欄位使用 Vendor Code 對應的顯示名稱。"""
        self.assertEqual(_ctb_eta_column_label("RAKEN", "Vendor Code"), "Vender code")
        self.assertEqual(_ctb_eta_column_label("AVTC", "Supplier site"), "Supplier site")

    def test_vendor_code_requires_letters_and_digits(self) -> None:
        """確認 Vendor Code 僅接受英數混合值，並將小寫字母轉成大寫。"""
        self.assertEqual(normalize_vendor_code("CNV11390"), "CNV11390")
        self.assertEqual(normalize_vendor_code("cnv114623"), "CNV114623")
        self.assertEqual(normalize_vendor_code(349), "")
        self.assertEqual(normalize_vendor_code("349"), "")
        self.assertEqual(normalize_vendor_code("supplier"), "")
        self.assertEqual(normalize_vendor_code("CNV 11390"), "")

    def test_balance_ttl_closes_block_without_becoming_a_schedule_group(self) -> None:
        """確認 Balance TTL 會結束分組區塊，但不會成為排程目標。"""
        rows = [
            _RakenRow(7, "demand", "P100", "", "", None, [0]),
            _RakenRow(8, "demand", "P200", "", "", None, [0]),
            _RakenRow(10, "eta", "P100", "CNV100", "", 1, [0]),
            _RakenRow(11, "eta", "P200", "CNV200", "", 1, [0]),
            _RakenRow(13, "balance", "Balance（P1）", "", "", None, [-5], "Balance"),
            _RakenRow(14, "balance", "Balance（VendorA）", "", "", None, [-5], "Balance（VendorA）"),
            _RakenRow(15, "balance", "P200", "", "", None, [-5], "Balance TTL"),
        ]

        groups = _groups(rows)

        self.assertEqual([group.balance.row for group in groups], [13, 14])

    def test_ratio_allocations_are_whole_numbers_and_preserve_total(self) -> None:
        """確認按比例分配後的數量是整數，且加總維持原總量。"""
        self.assertEqual(
            _round_allocations({"CNV100": 3, "CNV200": 1}, 11),
            {"CNV100": 8, "CNV200": 3},
        )
        self.assertEqual(_round_allocations({5: 2, 6: 1}, 2), {5: 1, 6: 1})

    def test_direct_ctb_uses_positive_opo_and_vendor_ratio(self) -> None:
        """確認產生 CTB 時只將 OPO 正數的 Vendor 納入 ETA 比例分配。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "raken.xlsx"
            output = Path(temp_dir) / "CTB.xlsx"
            eta_output = Path(temp_dir) / "ETA.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CTB"
            worksheet.cell(2, 17).value = dt.date(2026, 12, 1)
            worksheet.cell(2, 18).value = dt.date(2026, 12, 8)
            worksheet.cell(2, 19).value = dt.date(2026, 12, 15)
            worksheet.cell(3, 1).value = "ITEM"
            worksheet.cell(3, 6).value = "Vendor Code"
            worksheet.cell(3, 8).value = "MOQ"
            worksheet.cell(3, 13).value = "Open PO"
            worksheet.cell(3, 14).value = "demand"
            worksheet.cell(4, 1).value = "P1"
            worksheet.cell(4, 14).value = "demand"
            worksheet.cell(4, 15).value = 5.5
            worksheet.cell(4, 17).value = -10.5
            worksheet.cell(4, 18).value = 0
            worksheet.cell(4, 19).value = 0
            worksheet.cell(5, 1).value = "P1"
            worksheet.cell(5, 6).value = "CNV100"
            worksheet.cell(5, 13).value = 3
            worksheet.cell(5, 8).value = 1
            worksheet.cell(5, 14).value = "ETA"
            worksheet.cell(6, 1).value = "P1"
            worksheet.cell(6, 6).value = "CNV200"
            worksheet.cell(6, 13).value = 1
            worksheet.cell(6, 8).value = 1
            worksheet.cell(6, 14).value = "ETA"
            worksheet.cell(7, 1).value = "P1"
            worksheet.cell(7, 6).value = "CNV300"
            worksheet.cell(7, 13).value = 0
            worksheet.cell(7, 8).value = 1
            worksheet.cell(7, 14).value = "ETA"
            worksheet.cell(5, 17).value = 20
            worksheet.cell(7, 17).value = 2
            worksheet.cell(8, 1).value = "P1"
            worksheet.cell(8, 14).value = "Balance"
            worksheet.cell(8, 17).value = "=Q4+Q5+Q6+Q7"
            worksheet.cell(8, 18).value = "=Q8+R5+R6+R7-R4"
            worksheet.cell(8, 19).value = "=R8+S5+S6+S7-R4"
            worksheet.cell(9, 14).value = "Balance TTL"
            worksheet.cell(9, 17).value = "=SUM(Q4:Q7)"
            worksheet.cell(9, 18).value = "=Q9+SUM(R5:R7)-R4"
            worksheet.cell(9, 19).value = "=R9+SUM(S5:S7)-S4"
            workbook.save(source)
            workbook.close()

            layout = read_raken_ctb_layout(source)
            self.assertEqual(layout.period_columns, (17, 18, 19))
            self.assertEqual(layout.moq_col, 8)
            self.assertEqual(
                read_raken_ctb_vendor_codes(source),
                (("CNV100", ""), ("CNV200", "")),
            )
            info = generate_raken_ctb(
                source,
                output,
                eta_output,
                lead_days_by_vendor_code={"CNV100": 0, "CNV200": 0},
            )
            self.assertEqual(info["generated_eta_rows"], 2)

            result = load_workbook(output, data_only=False, read_only=True)
            try:
                sheet = result["CTB"]
                self.assertEqual(sheet.cell(4, 15).value, 6)
                self.assertEqual(sheet.cell(4, 17).value, -11)
                self.assertEqual(sheet.cell(4, 17).number_format, "#,##0.##;[Red]-#,##0.##;0")
                self.assertEqual(sheet.cell(4, 17).font.color.rgb, "FFFF0000")
                self.assertEqual(sheet.cell(5, 17).value, 8)
                self.assertEqual(sheet.cell(6, 17).value, 3)
                self.assertIsNone(sheet.cell(7, 17).value)
                self.assertEqual(sheet.cell(8, 17).value, "=Q4+Q5+Q6+Q7")
                self.assertEqual(sheet.cell(8, 18).value, "=Q8+R5+R6+R7-R4")
                self.assertEqual(sheet.cell(9, 17).value, "=SUM(Q4:Q7)")
                self.assertEqual(result.calculation.calcMode, "auto")
                self.assertTrue(result.calculation.fullCalcOnLoad)
                self.assertTrue(result.calculation.forceFullCalc)
                for col in (1, 14, 19):
                    self.assertEqual(sheet.cell(9, col).border.bottom.style, "medium")
                self.assertIsNone(sheet.cell(8, 1).border.bottom.style)
                self.assertIsNone(sheet.cell(5, 1).border.bottom.style)
            finally:
                result.close()

    def test_direct_ctb_rounds_shortage_to_largest_moq_and_carries_forward(self) -> None:
        """確認同料號以最大 MOQ 取整，且取整後的 ETA 會抵扣後續不足量。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "raken.xlsx"
            output = Path(temp_dir) / "CTB.xlsx"
            eta_output = Path(temp_dir) / "ETA.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CTB"
            for col, day in zip((17, 18, 19), (1, 8, 15)):
                worksheet.cell(2, col).value = dt.date(2026, 12, day)
            worksheet.cell(3, 1).value = "Part No"
            worksheet.cell(3, 6).value = "Vendor Code"
            worksheet.cell(3, 8).value = "MOQ"
            worksheet.cell(3, 13).value = "OPO"
            worksheet.cell(3, 14).value = "Row Type"
            worksheet.cell(4, 1).value = "P1"
            worksheet.cell(4, 14).value = "Demand"
            worksheet.cell(4, 18).value = 10688
            worksheet.cell(4, 19).value = 8643
            worksheet.cell(5, 1).value = "P1"
            worksheet.cell(5, 6).value = "CNV100"
            worksheet.cell(5, 8).value = 5000
            worksheet.cell(5, 13).value = 3
            worksheet.cell(5, 14).value = "ETA"
            worksheet.cell(6, 1).value = "P1"
            worksheet.cell(6, 6).value = "CNV200"
            worksheet.cell(6, 8).value = 10000
            worksheet.cell(6, 13).value = 1
            worksheet.cell(6, 14).value = "ETA"
            worksheet.cell(7, 1).value = "P1"
            worksheet.cell(7, 14).value = "Balance"
            for col, balance in zip((17, 18, 19), (-5669, -16357, -25000)):
                worksheet.cell(7, col).value = balance
            workbook.save(source)
            workbook.close()

            info = generate_raken_ctb(
                source,
                output,
                eta_output,
                lead_days_by_vendor_code={"CNV100": 0, "CNV200": 0},
            )

            result = load_workbook(output, data_only=True, read_only=True)
            try:
                sheet = result["CTB"]
                for col in (17, 18, 19):
                    row5_quantity = sheet.cell(5, col).value or 0
                    row6_quantity = sheet.cell(6, col).value or 0
                    self.assertEqual(row5_quantity + row6_quantity, 10000)
                    self.assertEqual(row5_quantity % 10000, 0)
                    self.assertEqual(row6_quantity % 10000, 0)
                    self.assertEqual(sheet.cell(5, col).number_format, "#,##0.##;[Red]-#,##0.##;0")
                self.assertEqual(sheet.cell(5, 17).value, 10000)
                self.assertIsNone(sheet.cell(6, 17).value)
                self.assertEqual(info["generated_eta_rows"], 1)
            finally:
                result.close()

            eta_result = load_workbook(eta_output, data_only=True, read_only=True)
            try:
                self.assertEqual(eta_result.active.cell(5, 5).value, 10000)
                self.assertEqual(eta_result.active.cell(5, 5).number_format, "#,##0.##;[Red]-#,##0.##;0")
            finally:
                eta_result.close()

    def test_missing_moq_value_passes_input_check_but_marks_eta_row(self) -> None:
        """確認 MOQ 欄位存在時空白值可通過檢查，並紅字標註而不排程。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            input_root = Path(temp_dir) / "input"
            input_dir = input_root / "RAKEN" / "CTB"
            input_dir.mkdir(parents=True)
            source = input_dir / "raken.xlsx"
            output = Path(temp_dir) / "CTB.xlsx"
            eta_output = Path(temp_dir) / "ETA.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CTB"
            for col, day in zip((17, 18, 19), (1, 8, 15)):
                worksheet.cell(2, col).value = dt.date(2026, 12, day)
            worksheet.cell(3, 1).value = "Part No"
            worksheet.cell(3, 6).value = "Vendor Code"
            worksheet.cell(3, 8).value = "MOQ"
            worksheet.cell(3, 13).value = "OPO"
            worksheet.cell(3, 14).value = "Row Type"
            worksheet.cell(4, 1).value = "P1"
            worksheet.cell(4, 6).value = "CNV100"
            worksheet.cell(4, 13).value = 3
            worksheet.cell(4, 14).value = "ETA"
            worksheet.cell(5, 1).value = "P1"
            worksheet.cell(5, 14).value = "Balance"
            worksheet.cell(5, 17).value = -100
            workbook.save(source)
            workbook.close()

            checks = check_sources("RAKEN", "ctb", input_root)
            self.assertEqual(checks[0].status, "ok")
            self.assertEqual(read_raken_ctb_vendor_codes(source), ())
            info = generate_raken_ctb(source, output, eta_output, lead_days_by_vendor_code={"CNV100": 0})
            self.assertEqual(info["generated_eta_rows"], 0)
            self.assertEqual(info["missing_moq_eta_rows"], 1)

            result = load_workbook(output, data_only=True, read_only=True)
            try:
                warning_cell = result["CTB"].cell(4, 17)
                self.assertEqual(warning_cell.value, "缺少MOQ資訊，不進行排程")
                self.assertEqual(warning_cell.font.color.rgb, "FFFF0000")
                self.assertIsNone(result["CTB"].cell(4, 18).value)
            finally:
                result.close()

    def test_raken_ctb_input_requires_moq_header(self) -> None:
        """確認來源 CTB 缺少 MOQ 欄位時，檢查會阻止排程。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            input_root = Path(temp_dir) / "input"
            input_dir = input_root / "RAKEN" / "CTB"
            input_dir.mkdir(parents=True)
            source = input_dir / "raken.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CTB"
            for col, day in zip((17, 18, 19), (1, 8, 15)):
                worksheet.cell(2, col).value = dt.date(2026, 12, day)
            worksheet.cell(3, 1).value = "Part No"
            worksheet.cell(3, 6).value = "Vendor Code"
            worksheet.cell(3, 13).value = "OPO"
            worksheet.cell(3, 14).value = "Row Type"
            workbook.save(source)
            workbook.close()

            checks = check_sources("RAKEN", "ctb", input_root)

        self.assertEqual(checks[0].status, "missing")
        self.assertIn("缺少 MOQ 欄位", checks[0].detail)

    def test_raken_dps_pp_input_check_only_requires_dps_and_pp(self) -> None:
        """確認舊版 RAKEN DPS/PP 模式的來源檢查會檢查 DPS 與 PP。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            input_root = Path(temp_dir) / "input"
            expected = (
                SourceCheck("dps", "DPS", "ok", "found"),
                SourceCheck("pp", "PP", "ok", "found"),
            )
            from unittest.mock import patch

            with (
                patch("buyer_reports.source_check._check_dps", return_value=expected[0]) as dps_check,
                patch("buyer_reports.source_check._check_pp", return_value=expected[1]) as pp_check,
            ):
                checks = check_sources("RAKEN", "dps-pp", input_root)

            self.assertEqual(checks, expected)
            dps_check.assert_called_once()
            pp_check.assert_called_once()

    def test_missing_raken_ctb_is_reported_instead_of_exiting(self) -> None:
        """確認找不到 RAKEN CTB 檔案時會回報 missing 狀態，而非直接結束。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            checks = check_sources("RAKEN", "ctb", Path(temp_dir) / "input")
        self.assertEqual(len(checks), 1)
        self.assertEqual(checks[0].key, "raken-ctb")
        self.assertEqual(checks[0].status, "missing")


if __name__ == "__main__":
    unittest.main()
