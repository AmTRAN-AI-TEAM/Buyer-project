from __future__ import annotations

import argparse
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from buyer_reports.runner import (
    _error_message,
    build_parser,
    candidate_paths,
    find_input_candidates,
    run_reports,
)
from buyer_reports.runner_components.models import RunContext


class _Progress:
    def __init__(self, total: int):
        self.total = total
        self.steps = []

    def __enter__(self):
        return self

    def __exit__(self, *_args):
        return False

    def step(self, label: str) -> None:
        self.steps.append(label)


def _run_args(root: Path, *, raken_mode: str = "dps-pp") -> argparse.Namespace:
    return argparse.Namespace(
        input_dir=root / "input",
        out_dir=root / "output",
        customers=[{
            "name": "RAKEN",
            "dps_mode": "merge_all",
            "pp_mode": "first_valid",
            "dps_pp_dps_weeks_ahead": 2,
            "dps_pp_late_dps_mode": "drop",
            "dps_drop_zero_total_rows": True,
            "dps_trim_trailing_zero_dates": True,
        }],
        avtc_mode="dps-pp",
        raken_mode=raken_mode,
        skip_dps=False,
        skip_pp=False,
        skip_dps_pp=False,
        skip_ctb=False,
        sheet_config_loaded=True,
        sheet_config_path=root / "buyer_reports.ini",
        dps_sheet_keywords=("DPS",),
        pp_sheet_keywords=("PP", "Data"),
        dps_part_number_headers=("AVTC P/N",),
        pp_part_number_field_keywords=("Part Number",),
        context_warnings=[],
    )


class RunnerInputTests(unittest.TestCase):
    def test_parser_normalizes_customer_and_rejects_unsupported_customer(self) -> None:
        args = build_parser(Path("/project")).parse_args(["--customer", "rAkEn", "--raken-mode", "ctb"])
        self.assertEqual(args.customer, "raken")
        self.assertEqual(args.raken_mode, "ctb")
        with self.assertRaises(SystemExit):
            build_parser(Path("/project")).parse_args(["--customer", "other"])

    def test_explicit_input_path_takes_precedence_over_search(self) -> None:
        explicit = Path("/chosen/DPS.xlsx")
        self.assertEqual(candidate_paths(explicit, Path("/unused"), ("DPS",), "DPS"), [explicit])

    def test_candidate_search_excludes_lock_files_and_reports_missing_input(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            folder = Path(temp_dir)
            (folder / "old DPS.xlsx").touch()
            (folder / "~$locked DPS.xlsx").touch()
            found = find_input_candidates(folder, ("DPS",), "DPS")
            self.assertEqual([path.name for path in found], ["old DPS.xlsx"])
            with self.assertRaisesRegex(SystemExit, "找不到 PP 檔"):
                find_input_candidates(folder, ("PP",), "PP")

    def test_error_message_formats_system_exit_and_regular_exceptions(self) -> None:
        self.assertEqual(_error_message(SystemExit("bad workbook")), "bad workbook")
        self.assertEqual(_error_message(ValueError("bad value")), "bad value")


class RunnerWorkflowTests(unittest.TestCase):
    def test_ctb_only_mode_dispatches_only_ctb_runner(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            context = RunContext(
                name="RAKEN",
                input_dir=root / "input" / "RAKEN" / "CTB",
                out_dir=root / "output" / "RAKEN" / "CTB",
                dps_mode="merge_all",
                pp_mode="first_valid",
                dps_pp_dps_weeks_ahead=2,
                dps_pp_dps_weeks_source="test",
                dps_pp_late_dps_mode="drop",
                dps_drop_zero_total_rows=True,
                dps_trim_trailing_zero_dates=True,
            )
            result = {"customer": "RAKEN", "kind": "CTB", "ok": True, "output": root / "CTB.xlsx"}
            with (
                patch("buyer_reports.runner.build_run_contexts", return_value=[context]),
                patch("buyer_reports.runner.setup_run_log", return_value=()),
                patch("buyer_reports.runner.prepare_ctb_eta_settings"),
                patch("buyer_reports.runner._ctb_task_enabled_for_context", return_value=True),
                patch("buyer_reports.runner.Progress", side_effect=lambda total: _Progress(total)),
                patch("buyer_reports.runner.log"),
                patch("buyer_reports.runner.run_ctb_report", return_value=result) as run_ctb,
                patch("buyer_reports.runner.run_dps_report") as run_dps,
                patch("buyer_reports.runner.run_pp_report") as run_pp,
                patch("buyer_reports.runner.run_dps_pp_report") as run_dps_pp,
            ):
                success = run_reports(_run_args(root, raken_mode="ctb"))

        self.assertTrue(success)
        run_ctb.assert_called_once()
        run_dps.assert_not_called()
        run_pp.assert_not_called()
        run_dps_pp.assert_not_called()

    def test_failed_dps_pp_gates_ctb_to_avoid_using_a_stale_output(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            context = RunContext(
                name="AVTC",
                input_dir=root / "input" / "AVTC" / "DPS_PP",
                out_dir=root / "output" / "AVTC" / "DPS_PP",
                dps_mode="first_valid",
                pp_mode="first_valid",
                dps_pp_dps_weeks_ahead=5,
                dps_pp_dps_weeks_source="test",
                dps_pp_late_dps_mode="merge_to_cutoff",
                dps_drop_zero_total_rows=False,
                dps_trim_trailing_zero_dates=False,
            )
            dps_pp_failure = {
                "customer": "AVTC", "kind": "DPS+PP", "ok": False,
                "error": "synthetic failure", "output": root / "DPS+PP.xlsx",
            }
            args = _run_args(root)
            args.customers[0]["name"] = "AVTC"
            args.avtc_mode = "dps-pp"
            with (
                patch("buyer_reports.runner.build_run_contexts", return_value=[context]),
                patch("buyer_reports.runner.setup_run_log", return_value=()),
                patch("buyer_reports.runner.prepare_ctb_eta_settings"),
                patch("buyer_reports.runner._ctb_task_enabled_for_context", return_value=True),
                patch("buyer_reports.runner.Progress", side_effect=lambda total: _Progress(total)),
                patch("buyer_reports.runner.log"),
                patch("buyer_reports.runner.run_dps_report", return_value={"customer": "AVTC", "kind": "DPS", "ok": True, "output": root / "DPS.xlsx"}),
                patch("buyer_reports.runner.run_pp_report", return_value={"customer": "AVTC", "kind": "PP", "ok": True, "output": root / "PP.xlsx"}),
                patch("buyer_reports.runner.run_dps_pp_report", return_value=dps_pp_failure),
                patch("buyer_reports.runner.run_ctb_report") as run_ctb,
            ):
                success = run_reports(args)

        self.assertFalse(success)
        run_ctb.assert_not_called()


if __name__ == "__main__":
    unittest.main()
