from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

from buyer_reports.common import (
    CtbEtaConfigEntry,
    copy_cell_format,
    copy_column_layout,
    copy_row_layout,
    ctb_eta_config_file_name,
    enforce_output_types,
    enforce_text_range,
    find_header_row,
    find_total_col,
    first_existing_sheet,
    first_sheet_containing,
    first_sheet_matching_keywords,
    load_ctb_eta_config,
    load_sheet_detection_config,
    normalize_part_number,
    number_value,
    save_ctb_eta_config,
    set_filter_to_used_range,
    sync_ctb_eta_config,
    text_value,
    unhide_workbook_columns,
    write_number_cell,
    write_text_cell,
)


class CommonConfigFileTests(unittest.TestCase):
    def test_ctb_eta_config_round_trip_normalizes_entries_and_metadata(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "eta.ini"
            saved = save_ctb_eta_config(
                path,
                12,
                {"abc-1": {"display": "ABC-1", "days": "8", "supplier": "Supplier A", "note": "rush"}},
                {"new-2": ("NEW-2", 12, "Supplier B", "review")},
            )
            loaded = load_ctb_eta_config(path)

        self.assertEqual(saved["default_lead_days"], 12)
        self.assertEqual(loaded["lead_days_by_supplier_site"], {"abc-1": 8, "new-2": 12})
        confirmed = loaded["confirmed_supplier_site_entries"]["abc-1"]
        pending = loaded["new_supplier_site_entries"]["new-2"]
        self.assertEqual((confirmed.supplier, confirmed.note), ("Supplier A", "rush"))
        self.assertEqual((pending.supplier, pending.note), ("Supplier B", "review"))
        self.assertEqual(ctb_eta_config_file_name(" rAkEn "), "Raken_ctb_vendor_code_days.ini")
        self.assertEqual(ctb_eta_config_file_name("unknown"), "ctb_eta_days.ini")

    def test_ctb_eta_sync_promotes_pending_entries_and_preserves_existing_days(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            first = sync_ctb_eta_config(root, [("VC-1", "Vendor One"), ("VC-1", "")])
            second = sync_ctb_eta_config(root, [{"site": "VC-1", "supplier": "Vendor One"}, ("VC-2", "Vendor Two")])
            saved = save_ctb_eta_config(
                root / "ctb_eta_days.ini",
                20,
                {"vc-1": CtbEtaConfigEntry("VC-1", 9, "Vendor One", "kept")},
                {},
            )
            third = sync_ctb_eta_config(root, [("VC-1", "Vendor Updated"), ("VC-2", "Vendor Two")])

        self.assertEqual(first["new_supplier_sites"], ("VC-1",))
        self.assertEqual(second["promoted_supplier_sites"], ("VC-1",))
        self.assertEqual(second["new_supplier_sites"], ("VC-2",))
        self.assertEqual(saved["lead_days_by_supplier_site"]["vc-1"], 9)
        self.assertEqual(third["confirmed_supplier_site_entries"]["vc-1"].days, 9)
        self.assertEqual(third["confirmed_supplier_site_entries"]["vc-1"].supplier, "Vendor Updated")

    def test_sheet_detection_uses_defaults_and_reads_customer_overrides(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            defaults = load_sheet_detection_config(root)
            (root / "buyer_reports.ini").write_text(
                "[sheet_detection]\ndps_sheet_keywords = Demand; Plan\n"
                "pp_sheet_keywords = Supply, Flat\n"
                "[dps]\npart_number_headers = Part No; P/N\n"
                "[pp]\npart_number_field_keywords = Item; Part Number\n"
                "[customers]\nnames = AVTC; RAKEN\n"
                "[customer.AVTC]\ndps_mode = merge_all\npp_mode = first_valid\n"
                "dps_pp_dps_weeks_ahead = 7\ndps_pp_late_dps_mode = cutoff\n"
                "dps_drop_zero_total_rows = yes\ndps_trim_trailing_zero_dates = true\n",
                encoding="utf-8",
            )
            configured = load_sheet_detection_config(root)

        self.assertFalse(defaults["loaded"])
        self.assertTrue(configured["loaded"])
        self.assertEqual(configured["dps_sheet_keywords"], ("Demand", "Plan"))
        self.assertEqual(configured["pp_part_number_field_keywords"], ("Item", "Part Number"))
        avtc = configured["customers"][0]
        self.assertEqual(avtc["dps_mode"], "merge_all")
        self.assertEqual(avtc["dps_pp_dps_weeks_ahead"], 7)
        self.assertEqual(avtc["dps_pp_late_dps_mode"], "merge_to_cutoff")
        self.assertTrue(avtc["dps_drop_zero_total_rows"])
        self.assertTrue(configured["customers"][1]["dps_trim_trailing_zero_dates"])


class CommonExcelHelperTests(unittest.TestCase):
    def test_output_cells_enforce_text_and_number_types(self) -> None:
        workbook = Workbook()
        worksheet = workbook.active
        write_text_cell(worksheet["A1"], 123)
        write_text_cell(worksheet["A2"], True)
        write_number_cell(worksheet["B1"], "1,234.5")
        write_number_cell(worksheet["B2"], "not a number")
        worksheet["C1"] = 123
        worksheet["C2"] = 4.25
        enforce_output_types(worksheet, 2, 3, text_cols={1}, number_cols={2, 3})
        header_sheet = workbook.create_sheet("Header")
        header_sheet["A1"] = 42
        enforce_output_types(header_sheet, 1, 1, text_rows={1})

        self.assertEqual((worksheet["A1"].value, worksheet["A1"].number_format), ("123", "@"))
        self.assertEqual(worksheet["A2"].value, "")
        self.assertEqual(worksheet["B1"].value, 1234.5)
        self.assertIsNone(worksheet["B2"].value)
        self.assertEqual(worksheet["C2"].value, 4.25)
        self.assertEqual(number_value(False), None)
        self.assertEqual(text_value(4.0), "4")
        self.assertEqual(header_sheet["A1"].value, "42")
        enforce_text_range(worksheet, 2, 3)
        self.assertEqual(worksheet["C2"].value, "4.25")
        workbook.close()

    def test_sheet_header_and_part_number_helpers_report_matches_and_errors(self) -> None:
        workbook = Workbook()
        workbook.active.title = "Overview"
        data = workbook.create_sheet("DPS Demand")
        data.append(["info"])
        data.append(["Line", "W/O", "P/N", "total(qty)"])

        self.assertEqual(first_existing_sheet(workbook, ("missing", "DPS Demand")), "DPS Demand")
        self.assertEqual(first_sheet_containing(workbook, "demand"), data)
        self.assertEqual(first_sheet_matching_keywords(workbook, ("DPS",)), data)
        self.assertEqual(find_header_row(data, ("Line", "W/O", "P/N")), 2)
        self.assertEqual(find_total_col(data, header_row=2), 4)
        self.assertEqual(normalize_part_number(" 00-1 "), "00-1")
        with self.assertRaisesRegex(SystemExit, "找不到名稱包含 XYZ"):
            first_sheet_matching_keywords(workbook, ("XYZ",))
        with self.assertRaisesRegex(SystemExit, "找不到含有下列欄位"):
            find_header_row(data, ("missing",))
        workbook.close()

    def test_layout_helpers_copy_styles_dimensions_and_unhide_every_sheet(self) -> None:
        source_book = Workbook()
        source = source_book.active
        source["A1"] = "Header"
        source["A1"].font = Font(bold=True)
        source.column_dimensions["A"].width = 27
        source.column_dimensions["A"].hidden = True
        source.row_dimensions[1].height = 31
        source.row_dimensions[1].hidden = True
        target_book = Workbook()
        target = target_book.active
        copy_cell_format(source["A1"], target["A1"])
        copy_column_layout(source, target, 1, 2)
        copy_row_layout(source, target, 1, 1)
        set_filter_to_used_range(target, 3, 4)
        target_book.create_sheet("Second").column_dimensions["B"].hidden = True
        target.freeze_panes = "B2"
        unhide_workbook_columns(target_book)

        self.assertTrue(target["A1"].font.bold)
        self.assertEqual(target.column_dimensions["B"].width, 27)
        self.assertFalse(target.column_dimensions["B"].hidden)
        self.assertEqual(target.row_dimensions[1].height, 31)
        self.assertEqual(target.auto_filter.ref, "A1:C4")
        self.assertIsNone(target.freeze_panes)
        self.assertFalse(target_book["Second"].column_dimensions["B"].hidden)
        source_book.close()
        target_book.close()

    def test_date_header_recognizes_native_date_only(self) -> None:
        workbook = Workbook()
        worksheet = workbook.active
        worksheet["A1"] = dt.date(2026, 1, 2)
        worksheet["A2"] = "Jan-26"
        from buyer_reports.common import header_date

        self.assertEqual(header_date(worksheet["A1"]), dt.date(2026, 1, 2))
        self.assertIsNone(header_date(worksheet["A2"]))
        workbook.close()


if __name__ == "__main__":
    unittest.main()
