from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from buyer_reports.pp import (
    _read_pivot_pp_data,
    build_pp_periods,
    generate_pp,
    index_cache_periods,
    parse_cache_week,
    read_pp_data,
)


def _write_flat_pp(path: Path, *, valid_headers: bool = True) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "PP Data"
    if valid_headers:
        worksheet.append(["Customer", "Model", "Part Number", "Base on model", "WK27", "WK27 Mon", "WK28", "Aug-26"])
        worksheet.append(["C1", "M1", "P-1", "BASE-1", 2, 3, 4, 5])
        worksheet.append(["C2", "M2", "P-2", "BASE-1", 1, 0, 2, 0])
    else:
        worksheet.append(["Customer", "Model", "Item", "Quantity"])
        worksheet.append(["C1", "M1", "P-1", 10])
    workbook.save(path)
    workbook.close()


class PpReaderTests(unittest.TestCase):
    def test_reads_supported_flat_layout_and_sums_duplicate_week_columns(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "PP-20260701.xlsx"
            _write_flat_pp(source)

            data = read_pp_data(
                source,
                start_week=27,
                base_year="26",
                report_date=dt.date(2026, 7, 1),
            )

        self.assertEqual(data["source_format"], "flat")
        self.assertEqual(data["periods"], ["WK27", "WK28", "Aug-26"])
        self.assertEqual(data["aggregate"][data["source_order"][0]]["WK27"], 5)
        self.assertEqual(data["source_part_by_key"][data["source_order"][0]], "P-1")
        self.assertEqual(data["display_part_by_key"][data["source_order"][0]], "BASE-1")
        self.assertEqual(data["base_on_model_rows"], 2)
        self.assertEqual(data["base_on_model_duplicate_display_rows"], 1)
        self.assertFalse(data["plan_filter_applied"])

    def test_rejects_flat_sheet_without_required_fields_and_periods(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            source = Path(temp_dir) / "PP-invalid.xlsx"
            _write_flat_pp(source, valid_headers=False)

            with self.assertRaisesRegex(SystemExit, "無法以非樞紐 PP 工作表讀取"):
                read_pp_data(source, report_date=dt.date(2026, 7, 1))

    def test_generate_pp_writes_filtered_period_totals_and_template_columns(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "PP-20260701.xlsx"
            output = root / "output" / "PP.xlsx"
            _write_flat_pp(source)

            result = generate_pp(
                source,
                output,
                start_week=27,
                base_year="26",
                report_date=dt.date(2026, 7, 1),
            )
            from openpyxl import load_workbook

            workbook = load_workbook(output, data_only=True)
            worksheet = workbook["PP整理後"]
            headers = [worksheet.cell(1, col).value for col in range(1, worksheet.max_column + 1)]
            data_row = [worksheet.cell(2, col).value for col in range(1, worksheet.max_column + 1)]
            workbook.close()

        self.assertEqual(result["rows"], 2)
        self.assertEqual(result["grand_total"], 17)
        self.assertEqual(result["dropped_zero"], 0)
        self.assertIn("total(WK27起)", headers)
        self.assertEqual(data_row[1], "BASE-1")
        self.assertEqual(data_row[3], 5)
        self.assertEqual(data_row[-1], 14)


class PpPivotPeriodTests(unittest.TestCase):
    def test_parses_cache_period_names_and_builds_layout_periods(self) -> None:
        fields = [
            "WK 26 26'Jun",
            "WK 27 Jul '26",
            "WK 28 Jul '26",
            "Aug-26",
            "Sep-26 FCST",
        ]
        weeks, months = index_cache_periods(fields)

        periods = build_pp_periods(
            fields,
            ["WK26 Jun", "WK27 Jul", "WK28", "Aug-26", "Sep26FCST"],
            base_year="26",
            start_week=27,
        )

        self.assertEqual(parse_cache_week(fields[1]), ("26", 27, "Jul"))
        self.assertEqual(weeks[("26", 27)], [1])
        self.assertEqual(months[("26", "Aug")], 3)
        self.assertEqual([label for label, _indexes in periods], ["WK26", "WK27", "WK28", "Aug-26", "Sep26FCST"])
        self.assertEqual(periods[1][1], [1])

    def test_missing_start_week_in_layout_is_rejected(self) -> None:
        with self.assertRaisesRegex(SystemExit, "找不到起始週 WK30"):
            build_pp_periods([], ["WK31 Jul"], base_year="26", start_week=30)

    def test_pivot_plan_filter_sums_duplicate_part_records(self) -> None:
        cache = {
            "fields": ["Customer", "Model", "Part Number", "Plan", "WK 27 Jul '26", "WK 28 Jul '26"],
            "records": [
                ["C1", "M1", "P-1", "Production Input", "5", "0"],
                ["C1", "M1", "P-1", "Production Input", "2", "3"],
                ["C2", "M2", "P-2", "Forecast", "90", "90"],
            ],
            "part_number_field": "Part Number",
            "definition_part": "xl/pivotCache/pivotCacheDefinition1.xml",
            "refreshed_date": dt.date(2026, 7, 1),
            "refreshed_by": "sample",
            "source_sheet": "Input",
        }
        layout = type("Layout", (), {
            "labels": ["WK27 Jul", "WK28"],
            "customers": ["C1"],
            "hidden_labels": [],
        })()
        with (
            patch("buyer_reports.pp.select_pp_pivot_source", return_value={
                "cache_definition": cache["definition_part"],
                "sheet_name": "PP",
                "pivot_table": "xl/pivotTables/pivotTable1.xml",
                "cache_id": "1",
            }),
            patch("buyer_reports.pp.parse_pivot_cache", return_value=cache),
            patch("buyer_reports.pp.read_layout", return_value=layout),
        ):
            data = _read_pivot_pp_data(
                Path("synthetic-PP.xlsx"),
                plan="Production Input",
                start_week=27,
                base_year="26",
                report_date=dt.date(2026, 7, 1),
                sheet_keywords=("PP",),
                part_number_keywords=("Part Number",),
            )

        self.assertTrue(data["plan_filter_applied"])
        self.assertEqual(data["records"], 3)
        self.assertEqual(data["plan_rows"], 2)
        self.assertEqual(data["source_order"], ["P-1"])
        self.assertEqual(data["aggregate"]["P-1"], {"WK27": 7.0, "WK28": 3.0})
        self.assertEqual(data["metadata"]["P-1"], ("C1", "M1"))


if __name__ == "__main__":
    unittest.main()
