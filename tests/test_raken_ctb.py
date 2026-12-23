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
    _apply_balance_borders,
    _groups,
    _round_allocations,
    generate_raken_ctb,
    normalize_vendor_code,
    read_raken_ctb_layout,
    read_raken_ctb_vendor_codes,
)


def _write_six_dates(worksheet, *, row: int = 2, start_column: int = 17) -> None:
    start = dt.date(2026, 12, 1)
    for offset in range(6):
        worksheet.cell(row, start_column + offset).value = start + dt.timedelta(days=7 * offset)


def _write_required_headers(worksheet, *, row: int = 3, include_moq: bool = True) -> None:
    worksheet.cell(row, 1).value = "Part No"
    worksheet.cell(row, 6).value = "Vendor Code"
    worksheet.cell(row, 7).value = "Rate"
    if include_moq:
        worksheet.cell(row, 8).value = "MOQ"
    worksheet.cell(row, 13).value = "OPO"
    worksheet.cell(row, 14).value = "ETA"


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

    def test_balance_and_next_demand_receive_medium_separator_borders(self) -> None:
        """確認 Balance 與下一組 Demand 之間會使用粗線，並保留 TTL 粗線。"""
        workbook = Workbook()
        worksheet = workbook.active
        rows = [
            _RakenRow(4, "balance", "P100", "", "", None, [0], "Balance"),
            _RakenRow(5, "demand", "P200", "", "", None, [0], "Demand"),
            _RakenRow(6, "balance", "P200", "", "", None, [0], "Balance"),
            _RakenRow(7, "balance", "", "", "", None, [0], "Balance TTL"),
        ]

        _apply_balance_borders(worksheet, rows, last_col=3)

        for col in range(1, 4):
            self.assertEqual(worksheet.cell(4, col).border.bottom.style, "medium")
            self.assertEqual(worksheet.cell(5, col).border.top.style, "medium")
            self.assertIsNone(worksheet.cell(6, col).border.bottom.style)
            self.assertEqual(worksheet.cell(7, col).border.bottom.style, "medium")
        workbook.close()

    def test_ratio_allocations_are_whole_numbers_and_preserve_total(self) -> None:
        """確認按比例分配後的數量是整數，且加總維持原總量。"""
        self.assertEqual(
            _round_allocations({"CNV100": 3, "CNV200": 1}, 11),
            {"CNV100": 8, "CNV200": 3},
        )
        self.assertEqual(_round_allocations({5: 2, 6: 1}, 2), {5: 1, 6: 1})

    def test_date_row_searches_upward_and_ignores_general_numbers(self) -> None:
        """確認從 ETA 標題列往上找，並略過 General 格式的日期序號。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "raken.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CTB"
            _write_required_headers(worksheet, row=4)
            for offset in range(7):
                worksheet.cell(1, 17 + offset).value = dt.date(2026, 10, 1) + dt.timedelta(days=offset)
            _write_six_dates(worksheet, row=2)
            for col in range(17, 23):
                worksheet.cell(3, col).value = 46000 + col
                worksheet.cell(3, col).number_format = "General"
            workbook.save(source)
            workbook.close()

            layout = read_raken_ctb_layout(source)

        self.assertEqual(layout.header_row, 4)
        self.assertEqual(layout.date_row, 2)
        self.assertEqual(layout.period_columns, (17, 18, 19, 20, 21, 22))

    def test_required_headers_and_exact_eta_title_are_checked_before_run(self) -> None:
        """確認缺少必要欄位或 ETA 標題不符時，來源檢查會阻止執行。"""
        for missing_column, replacement, expected_text in (
            (1, None, "Part No"),
            (6, None, "Vendor Code"),
            (7, None, "Rate"),
            (8, None, "MOQ"),
            (13, None, "OPO／Open PO"),
            (14, "demand", "ETA 標題"),
        ):
            with self.subTest(expected_text=expected_text), tempfile.TemporaryDirectory() as temp_dir:
                input_root = Path(temp_dir) / "input"
                input_dir = input_root / "RAKEN" / "CTB"
                input_dir.mkdir(parents=True)
                source = input_dir / "raken.xlsx"
                workbook = Workbook()
                worksheet = workbook.active
                worksheet.title = "CTB"
                _write_six_dates(worksheet)
                _write_required_headers(worksheet)
                worksheet.cell(3, missing_column).value = replacement
                workbook.save(source)
                workbook.close()

                checks = check_sources("RAKEN", "ctb", input_root)

                self.assertEqual(checks[0].status, "missing")
                self.assertIn(expected_text, checks[0].detail)

    def test_missing_part_number_in_detail_row_blocks_input(self) -> None:
        """確認 Demand／ETA 明細缺少 Part No 時會擋下輸入。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "raken.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CTB"
            _write_six_dates(worksheet)
            _write_required_headers(worksheet)
            worksheet.cell(4, 14).value = "demand"
            workbook.save(source)
            workbook.close()

            with self.assertRaisesRegex(ValueError, "缺少 Part No"):
                read_raken_ctb_layout(source)

    def test_balance_ttl_splits_alternate_parts_then_rounds_each_to_its_moq(self) -> None:
        """確認 TTL 不足量先按 OPO 拆分，再各自補至料號 MOQ 倍數。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "raken.xlsx"
            output = Path(temp_dir) / "CTB.xlsx"
            eta_output = Path(temp_dir) / "ETA.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CTB"
            worksheet.cell(4, 1).value = "Part No"
            worksheet.cell(4, 4).value = "Vendor Code"
            worksheet.cell(4, 6).value = "Rate"
            worksheet.cell(4, 8).value = "MOQ"
            worksheet.cell(4, 9).value = "OPO"
            worksheet.cell(4, 10).value = "ETA"
            for offset in range(6):
                worksheet.cell(4, 11 + offset).value = dt.date(2026, 11, 30) + dt.timedelta(days=7 * offset)
            worksheet.cell(5, 1).value = "PART-A"
            worksheet.cell(5, 10).value = "demand"
            worksheet.cell(6, 1).value = "PART-B"
            worksheet.cell(6, 10).value = "demand"
            worksheet.cell(7, 1).value = "PART-A"
            worksheet.cell(7, 4).value = "CNV100"
            worksheet.cell(7, 8).value = 5000
            worksheet.cell(7, 9).value = 3
            worksheet.cell(7, 10).value = "ETA"
            worksheet.cell(8, 1).value = "PART-B"
            worksheet.cell(8, 4).value = "CNV200"
            worksheet.cell(8, 8).value = 2000
            worksheet.cell(8, 9).value = 1
            worksheet.cell(8, 10).value = "ETA"
            worksheet.cell(9, 10).value = "Balance(TTL)"
            worksheet.cell(9, 11).value = -10000
            workbook.save(source)
            workbook.close()

            info = generate_raken_ctb(
                source,
                output,
                eta_output,
                lead_days_by_vendor_code={"CNV100": 0, "CNV200": 0},
            )

            result = load_workbook(output, data_only=False, read_only=True)
            try:
                sheet = result["CTB"]
                self.assertEqual(sheet.cell(7, 11).value, 10000)
                self.assertEqual(sheet.cell(8, 11).value, 4000)
                self.assertEqual(sheet.cell(7, 11).value % 5000, 0)
                self.assertEqual(sheet.cell(8, 11).value % 2000, 0)
                self.assertIn("K7", sheet.cell(9, 11).value)
                self.assertIn("K8", sheet.cell(9, 11).value)
                self.assertEqual(info["generated_eta_rows"], 2)
            finally:
                result.close()

    def test_direct_ctb_uses_positive_opo_and_vendor_ratio(self) -> None:
        """確認產生 CTB 時只將 OPO 正數的 Vendor 納入 ETA 比例分配。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "raken.xlsx"
            output = Path(temp_dir) / "CTB.xlsx"
            eta_output = Path(temp_dir) / "ETA.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CTB"
            _write_six_dates(worksheet)
            worksheet.cell(3, 1).value = "ITEM"
            worksheet.cell(3, 6).value = "Vendor Code"
            worksheet.cell(3, 7).value = "Rate"
            worksheet.cell(3, 8).value = "MOQ"
            worksheet.cell(3, 13).value = "Open PO"
            worksheet.cell(3, 14).value = "ETA"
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
            worksheet.cell(7, 13).value = None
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
            self.assertEqual(layout.period_columns, (17, 18, 19, 20, 21, 22))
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
                self.assertEqual(sheet.cell(2, 17).value.date(), dt.date(2026, 12, 1))
                self.assertEqual(sheet.cell(2, 17).number_format, "yyyy-mm-dd")
                self.assertEqual(sheet.cell(4, 15).value, 6)
                self.assertEqual(sheet.cell(4, 17).value, -11)
                self.assertEqual(sheet.cell(4, 17).number_format, "#,##0.##;[Red]-#,##0.##;0")
                self.assertEqual(sheet.cell(4, 17).font.color.rgb, "FFFF0000")
                self.assertEqual(sheet.cell(4, 14).fill.fill_type, "solid")
                self.assertEqual(sheet.cell(4, 14).fill.fgColor.rgb, "FF99FFCC")
                self.assertIsNone(sheet.cell(4, 17).fill.fill_type)
                self.assertEqual(sheet.cell(5, 17).value, 8)
                self.assertEqual(sheet.cell(6, 17).value, 3)
                self.assertIsNone(sheet.cell(7, 17).value)
                self.assertEqual(sheet.cell(8, 17).value, "=Q4+Q5+Q6+Q7")
                self.assertEqual(sheet.cell(8, 18).value, "=Q8+R5+R6+R7-R4")
                self.assertEqual(sheet.cell(9, 17).value, "=SUM(Q4:Q7)")
                self.assertEqual(sheet.cell(8, 14).fill.fill_type, "solid")
                self.assertEqual(sheet.cell(8, 14).fill.fgColor.rgb, "FFFFFF00")
                self.assertEqual(sheet.cell(8, 17).fill.fill_type, "solid")
                self.assertEqual(sheet.cell(8, 17).fill.fgColor.rgb, "FFFAC090")
                self.assertEqual(sheet.cell(9, 14).fill.fgColor.rgb, "FFFFFF00")
                self.assertEqual(sheet.cell(9, 17).fill.fgColor.rgb, "FFFAC090")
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
            _write_six_dates(worksheet)
            _write_required_headers(worksheet)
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
                for col, expected_total in ((17, 20000), (18, 0), (19, 20000)):
                    row5_quantity = sheet.cell(5, col).value or 0
                    row6_quantity = sheet.cell(6, col).value or 0
                    self.assertEqual(row5_quantity + row6_quantity, expected_total)
                    self.assertEqual(row5_quantity % 10000, 0)
                    self.assertEqual(row6_quantity % 10000, 0)
                    self.assertEqual(sheet.cell(5, col).number_format, "#,##0.##;[Red]-#,##0.##;0")
                self.assertEqual(sheet.cell(5, 17).value, 10000)
                self.assertEqual(sheet.cell(6, 17).value, 10000)
                self.assertEqual(info["generated_eta_rows"], 2)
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
            _write_six_dates(worksheet)
            _write_required_headers(worksheet)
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

    def test_blank_or_zero_opo_with_negative_balance_marks_no_eligible_eta(self) -> None:
        """確認 OPO 空白或為零不會標成缺 MOQ，但短缺時會標示無有效 ETA。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "raken.xlsx"
            output = Path(temp_dir) / "CTB.xlsx"
            eta_output = Path(temp_dir) / "ETA.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "CTB"
            _write_six_dates(worksheet)
            _write_required_headers(worksheet)
            for row_number, opo in ((4, None), (5, 0)):
                worksheet.cell(row_number, 1).value = "P1"
                worksheet.cell(row_number, 6).value = f"CNV{row_number}00"
                worksheet.cell(row_number, 13).value = opo
                worksheet.cell(row_number, 14).value = "ETA"
            worksheet.cell(6, 1).value = "P1"
            worksheet.cell(6, 14).value = "Balance"
            worksheet.cell(6, 17).value = -100
            workbook.save(source)
            workbook.close()

            info = generate_raken_ctb(
                source,
                output,
                eta_output,
                lead_days_by_vendor_code={"CNV400": 0, "CNV500": 0},
            )
            self.assertEqual(info["generated_eta_rows"], 0)
            self.assertEqual(info["missing_moq_eta_rows"], 0)

            result = load_workbook(output, data_only=True, read_only=True)
            try:
                sheet = result["CTB"]
                self.assertEqual(sheet.cell(4, 17).value, "無有效ETA，不排程")
                self.assertIsNone(sheet.cell(5, 17).value)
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
            _write_six_dates(worksheet)
            _write_required_headers(worksheet, include_moq=False)
            workbook.save(source)
            workbook.close()

            checks = check_sources("RAKEN", "ctb", input_root)

        self.assertEqual(checks[0].status, "missing")
        self.assertIn("MOQ", checks[0].detail)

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
