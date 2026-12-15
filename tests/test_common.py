from __future__ import annotations

import datetime as dt
import unittest

from openpyxl import Workbook

from buyer_reports.common import (
    clean_number,
    header_date,
    normalize_label,
    normalize_part_number,
    numeric,
    parse_bool,
    parse_date_arg,
    parse_dps_pp_late_dps_mode,
    parse_keyword_list,
    parse_positive_int,
    parse_report_mode,
    serial_to_date,
)


class CommonValueTests(unittest.TestCase):
    def test_parses_and_normalizes_configuration_values(self) -> None:
        self.assertEqual(parse_keyword_list(" DPS, PP;DPS\n CTB "), ("DPS", "PP", "CTB"))
        self.assertEqual(parse_report_mode("MERGE_ALL", "first_valid", "DPS"), "merge_all")
        self.assertEqual(parse_dps_pp_late_dps_mode("merge-to-cutoff", "drop", "DPS"), "merge_to_cutoff")
        self.assertEqual(parse_dps_pp_late_dps_mode("ignore", "merge_to_cutoff", "DPS"), "drop")
        self.assertEqual(parse_positive_int("0", 4, "weeks"), 0)
        self.assertEqual(parse_bool("yes", False, "enabled"), True)
        self.assertEqual(parse_bool("off", True, "enabled"), False)

    def test_invalid_configuration_falls_back_to_default(self) -> None:
        self.assertEqual(parse_report_mode("invalid", "first_valid", "PP"), "first_valid")
        self.assertEqual(parse_dps_pp_late_dps_mode("invalid", "drop", "DPS"), "drop")
        self.assertEqual(parse_positive_int("-3", 2, "weeks"), 2)
        self.assertEqual(parse_positive_int("nope", 2, "weeks"), 2)
        self.assertEqual(parse_bool("maybe", True, "enabled"), True)

    def test_normalizes_excel_text_numbers_and_date_forms(self) -> None:
        self.assertEqual(normalize_label("  Part\n  Number "), "part number")
        self.assertEqual(normalize_part_number(" P_x000a_1 "), "P\n1")
        self.assertEqual(numeric("1,250.5"), 1250.5)
        self.assertEqual(numeric(True), 0)
        self.assertEqual(numeric("#N/A"), 0)
        self.assertEqual(clean_number(8.0), 8)
        self.assertEqual(clean_number(8.25), 8.25)
        self.assertEqual(parse_date_arg("2026/06/18"), dt.date(2026, 6, 18))
        self.assertEqual(parse_date_arg("20260618"), dt.date(2026, 6, 18))
        self.assertEqual(serial_to_date(1), dt.date(1899, 12, 31))
        with self.assertRaisesRegex(Exception, "無法解析日期"):
            parse_date_arg("18-06-2026")

    def test_header_date_uses_date_values_or_excel_date_formats(self) -> None:
        workbook = Workbook()
        worksheet = workbook.active
        worksheet["A1"] = dt.datetime(2026, 6, 18, 12, 30)
        worksheet["A2"] = 46200
        worksheet["A2"].number_format = "yyyy-mm-dd"
        worksheet["A3"] = 46200
        worksheet["A4"] = "Jun-26"

        self.assertEqual(header_date(worksheet["A1"]), dt.date(2026, 6, 18))
        self.assertIsNotNone(header_date(worksheet["A2"]))
        self.assertIsNone(header_date(worksheet["A3"]))
        self.assertIsNone(header_date(worksheet["A4"]))
        workbook.close()


if __name__ == "__main__":
    unittest.main()
