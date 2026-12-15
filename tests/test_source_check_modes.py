from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from buyer_reports.source_check import (
    SourceCheck,
    _check_dps,
    _check_pp,
    _excel_files,
    _named_candidates,
    check_sources,
)


class SourceCheckModeTests(unittest.TestCase):
    def test_excel_candidate_scan_ignores_lock_files_and_non_xlsx_files(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            folder = Path(temp_dir)
            (folder / "a DPS.xlsx").touch()
            (folder / "~$b DPS.xlsx").touch()
            (folder / "c DPS.xls").touch()
            (folder / "unrelated.xlsx").touch()

            self.assertEqual([path.name for path in _excel_files(folder)], ["a DPS.xlsx", "unrelated.xlsx"])
            self.assertEqual([path.name for path in _named_candidates(folder, ("dps",))], ["a DPS.xlsx"])

    def test_dispatches_avtc_and_raken_workflow_modes_to_expected_folders(self) -> None:
        config = {"test": "config"}
        ok_dps = SourceCheck("dps", "DPS", "ok", "valid")
        ok_pp = SourceCheck("pp", "PP", "ok", "valid")
        ok_ctb = SourceCheck("ctb", "CTB", "ok", "valid")
        ok_raken = SourceCheck("raken-ctb", "RAKEN CTB", "ok", "valid")
        with (
            tempfile.TemporaryDirectory() as temp_dir,
            patch("buyer_reports.source_check.load_sheet_detection_config", return_value=config),
            patch("buyer_reports.source_check._check_dps", return_value=ok_dps) as check_dps,
            patch("buyer_reports.source_check._check_pp", return_value=ok_pp) as check_pp,
            patch("buyer_reports.source_check._check_ctb", return_value=ok_ctb) as check_ctb,
            patch("buyer_reports.source_check._check_raken_ctb", return_value=ok_raken) as check_raken,
        ):
            root = Path(temp_dir) / "input"
            self.assertEqual(check_sources("AVTC", "ctb", root), (ok_ctb,))
            check_ctb.assert_called_with(root / "AVTC" / "CTB")

            self.assertEqual(check_sources("AVTC", "dps-pp", root), (ok_dps, ok_pp))
            check_dps.assert_called_with(root / "AVTC" / "DPS_PP", config)
            check_pp.assert_called_with(root / "AVTC" / "DPS_PP", config)

            self.assertEqual(check_sources("RAKEN", "ctb", root), (ok_raken,))
            check_raken.assert_called_with(root / "RAKEN" / "CTB")

            self.assertEqual(check_sources("RAKEN", "dps-pp", root), (ok_dps, ok_pp))
            check_dps.assert_called_with(root / "RAKEN" / "DPS_PP", config)

    def test_unknown_customer_returns_blocking_error(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            checks = check_sources("OTHER", "ctb", Path(temp_dir) / "input")

        self.assertEqual(len(checks), 1)
        self.assertTrue(checks[0].blocks_run)
        self.assertIn("不支援的工廠選擇", checks[0].detail)

    def test_malformed_dps_and_pp_are_returned_as_checklist_errors(self) -> None:
        config = {
            "dps_sheet_keywords": ("DPS",),
            "dps_part_number_headers": ("AVTC P/N",),
            "pp_sheet_keywords": ("PP", "Data"),
            "pp_part_number_field_keywords": ("Part Number",),
        }
        with tempfile.TemporaryDirectory() as temp_dir:
            folder = Path(temp_dir)
            (folder / "DPS-invalid.xlsx").touch()
            (folder / "PP-invalid.xlsx").touch()
            with (
                patch("buyer_reports.source_check.read_dps_data", side_effect=SystemExit("DPS header missing")),
                patch("buyer_reports.source_check.read_pp_data", side_effect=SystemExit("PP pivot missing")),
            ):
                dps = _check_dps(folder, config)
                pp = _check_pp(folder, config)

        self.assertEqual(dps.status, "error")
        self.assertIn("DPS header missing", dps.detail)
        self.assertEqual(pp.status, "error")
        self.assertIn("PP pivot missing", pp.detail)


if __name__ == "__main__":
    unittest.main()
