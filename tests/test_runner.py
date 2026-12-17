from __future__ import annotations

import argparse
import datetime as dt
import tempfile
import unittest
from contextlib import ExitStack
from pathlib import Path
from unittest.mock import patch

from buyer_reports.runner import (
    _error_message,
    _matches_query,
    _ctb_eta_column_label,
    build_run_contexts,
    build_parser,
    candidate_paths,
    find_input_candidates,
    main,
    run_ctb_report,
    run_reports,
    should_prompt_avtc_mode,
    should_prompt_raken_mode,
)
from buyer_reports.runner_components.models import RunContext


class _Progress:
    def __init__(self, total: int):
        """建立可記錄進度步驟的輕量替代物，供 runner 測試使用。"""
        self.total = total
        self.steps = []

    def __enter__(self):
        """讓進度替代物可用於 with 區塊，並回傳自身。"""
        return self

    def __exit__(self, *_args):
        """結束 with 區塊且不攔截其中發生的例外。"""
        return False

    def step(self, label: str) -> None:
        """記錄 runner 回報的單一步驟標籤。"""
        self.steps.append(label)


def _run_args(root: Path, *, raken_mode: str = "dps-pp") -> argparse.Namespace:
    """建立 runner 測試共用的命令列參數預設值。"""
    return argparse.Namespace(
        input_dir=root / "input",
        out_dir=root / "output",
        dps=None,
        pp=None,
        dps_tail_cutoff="auto",
        include_star_parts=False,
        compare=False,
        pp_start_week="auto",
        pp_plan="Production Input",
        pp_base_year=None,
        pp_report_date=None,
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
        quiet=False,
    )


class RunnerInputTests(unittest.TestCase):
    def test_parser_normalizes_customer_and_rejects_unsupported_customer(self) -> None:
        """確認 CLI 會正規化客戶名稱，並拒絕不支援的客戶。"""
        args = build_parser(Path("/project")).parse_args(["--customer", "rAkEn", "--raken-mode", "ctb"])
        self.assertEqual(args.customer, "raken")
        self.assertEqual(args.raken_mode, "ctb")
        with self.assertRaises(SystemExit):
            build_parser(Path("/project")).parse_args(["--customer", "other"])

    def test_explicit_input_path_takes_precedence_over_search(self) -> None:
        """確認使用者指定的輸入檔路徑會優先於資料夾搜尋結果。"""
        explicit = Path("/chosen/DPS.xlsx")
        self.assertEqual(candidate_paths(explicit, Path("/unused"), ("DPS",), "DPS"), [explicit])

    def test_candidate_search_excludes_lock_files_and_reports_missing_input(self) -> None:
        """確認輸入搜尋會忽略 Excel 鎖定檔，找不到指定檔案時會回報錯誤。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            folder = Path(temp_dir)
            (folder / "old DPS.xlsx").touch()
            (folder / "~$locked DPS.xlsx").touch()
            found = find_input_candidates(folder, ("DPS",), "DPS")
            self.assertEqual([path.name for path in found], ["old DPS.xlsx"])
            with self.assertRaisesRegex(SystemExit, "找不到 PP 檔"):
                find_input_candidates(folder, ("PP",), "PP")

    def test_error_message_formats_system_exit_and_regular_exceptions(self) -> None:
        """確認 SystemExit 與一般例外都能轉成可顯示的錯誤訊息。"""
        self.assertEqual(_error_message(SystemExit("bad workbook")), "bad workbook")
        self.assertEqual(_error_message(ValueError("bad value")), "bad value")

    def test_context_builder_selects_nested_customer_mode_and_scope(self) -> None:
        """確認 context 會依客戶模式選取巢狀 CTB 輸入與輸出資料夾。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            args = _run_args(root)
            args.customers[0]["name"] = "RAKEN"
            args.customer_scope = "raken"
            args.raken_mode = "ctb"
            target = args.input_dir / "RAKEN" / "CTB"
            target.mkdir(parents=True)
            (target / "CTB-source.xlsx").touch()

            contexts = build_run_contexts(args)

        self.assertEqual(len(contexts), 1)
        self.assertEqual(contexts[0].input_dir, root / "input" / "RAKEN" / "CTB")
        self.assertEqual(contexts[0].out_dir, root / "output" / "RAKEN" / "CTB")
        self.assertEqual(contexts[0].name, "RAKEN")
        self.assertFalse(contexts[0].legacy)

    def test_context_builder_keeps_legacy_explicit_paths_and_root_fallback(self) -> None:
        """確認舊版明確檔案路徑與 input 根目錄 fallback 仍可建立 legacy context。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            args = _run_args(root)
            args.dps = root / "chosen.xlsx"
            explicit = build_run_contexts(args)
            args.dps = None
            (args.input_dir / "old-DPS.xlsx").touch()
            legacy = build_run_contexts(args)

        self.assertTrue(explicit[0].legacy)
        self.assertEqual(explicit[0].input_dir, root / "input")
        self.assertTrue(legacy[0].legacy)
        self.assertTrue(any("舊版 input 根目錄流程" in warning for warning in args.context_warnings))

    def test_context_builder_warns_about_root_files_and_skips_unselected_scopes(self) -> None:
        """確認 context 建立會警告放錯位置的檔案，並略過未選取的客戶範圍。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            args = _run_args(root)
            args.customers = [args.customers[0], {**args.customers[0], "name": "AVTC"}]
            args.customer_scope = "avtc"
            args.avtc_mode = "dps-pp"
            (args.input_dir / "RAKEN" / "DPS_PP" / "demand.xlsx").parent.mkdir(parents=True)
            (args.input_dir / "RAKEN" / "DPS_PP" / "demand.xlsx").touch()
            avtc_folder = args.input_dir / "AVTC"
            (avtc_folder / "DPS_PP").mkdir(parents=True)
            (avtc_folder / "DPS_PP" / "demand.xlsx").touch()
            (avtc_folder / "misplaced.xlsx").touch()
            (args.input_dir / "legacy.xlsx").touch()

            contexts = build_run_contexts(args)

        self.assertEqual([context.name for context in contexts], ["AVTC"])
        self.assertEqual(contexts[0].input_dir, root / "input" / "AVTC" / "DPS_PP")
        self.assertTrue(any("AVTC/input 根目錄" in warning for warning in args.context_warnings))
        self.assertTrue(any("input 根目錄下的 Excel 將不處理" in warning for warning in args.context_warnings))

    def test_context_builder_returns_empty_when_no_workbooks_exist(self) -> None:
        """確認沒有任何 Excel 輸入檔時不會建立執行 context。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            args = _run_args(Path(temp_dir))
            contexts = build_run_contexts(args)

        self.assertEqual(contexts, [])

    def test_prompt_and_search_helpers_cover_mode_conditions(self) -> None:
        """確認模式提示條件、搜尋文字比對和 CTB ETA 設定欄名轉換。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            args = _run_args(Path(temp_dir))
            args.avtc_mode = None
            args.raken_mode = None
            (args.input_dir / "AVTC" / "CTB").mkdir(parents=True)
            (args.input_dir / "AVTC" / "CTB" / "file.xlsx").touch()
            (args.input_dir / "RAKEN" / "DPS_PP").mkdir(parents=True)
            (args.input_dir / "RAKEN" / "DPS_PP" / "file.xlsx").touch()

            self.assertTrue(should_prompt_avtc_mode(args))
            self.assertTrue(should_prompt_raken_mode(args))
            args.quiet = True
            self.assertFalse(should_prompt_avtc_mode(args))
            args.quiet = False
            args.customer_scope = "avtc"
            self.assertFalse(should_prompt_raken_mode(args))

        self.assertTrue(_matches_query("Vendor ABC 12", "vendor"))
        self.assertTrue(_matches_query("Vendor ABC 12", "vendor**12"))
        self.assertFalse(_matches_query("Vendor ABC 12", "vendor**13"))
        self.assertEqual(_ctb_eta_column_label("RAKEN", "Vendor Code"), "Vender code")
        self.assertEqual(_ctb_eta_column_label("AVTC", "Vendor Code"), "Vendor Code")


class RunnerWorkflowTests(unittest.TestCase):
    def test_ctb_only_mode_dispatches_only_ctb_runner(self) -> None:
        """確認 CTB-only 模式只呼叫 CTB runner，不執行 DPS、PP 或 DPS+PP。"""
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

    def test_avtc_ctb_runner_routes_input_and_reports_progress(self) -> None:
        """確認 AVTC/CTB runner 尋找模板、呼叫產生器並回報進度與 compare 警告。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "input" / "AVTC CTB.xlsx"
            source.parent.mkdir(parents=True)
            source.touch()
            context = RunContext(
                name="AVTC", input_dir=source.parent, out_dir=root / "output" / "AVTC",
                dps_mode="first_valid", pp_mode="first_valid", dps_pp_dps_weeks_ahead=5,
                dps_pp_dps_weeks_source="test", dps_pp_late_dps_mode="drop",
                dps_drop_zero_total_rows=False, dps_trim_trailing_zero_dates=False,
            )
            args = _run_args(root)
            args.avtc_mode = "ctb"
            args.compare = True
            progress = _Progress(3)
            info = {
                "parts": 1, "demand_rows": 1, "eta_rows": 1, "other_rows": 1,
                "balance_rows": 1, "periods": 3, "template_sheets": ("CTB",),
                "skipped_categories": {"Obsolete": 1}, "eta_output": context.out_dir / "ETA.xlsx",
                "eta_report_rows": 1, "eta_report_periods": 3, "eta_report_sheets": ("CTB",),
            }

            def generate(**kwargs):
                kwargs["eta_progress_callback"]()
                return info

            with (
                patch("buyer_reports.runner.find_optional_ctb_template_workbook", return_value=source) as find_template,
                patch("buyer_reports.runner.generate_avtc_ctb_from_template", side_effect=generate) as generate_ctb,
                patch("buyer_reports.runner.log"),
                patch("buyer_reports.runner.warn") as warn,
            ):
                result = run_ctb_report(args, context, progress)

        self.assertTrue(result["ok"])
        self.assertEqual(result["output"], context.out_dir / "CTB.xlsx")
        self.assertEqual(result["eta_output"], info["eta_output"])
        find_template.assert_called_once_with(context.input_dir)
        generate_ctb.assert_called_once()
        self.assertEqual(generate_ctb.call_args.kwargs["template_path"], source)
        self.assertEqual(len(progress.steps), 3)
        warn.assert_called_once()  # --compare is reported as unsupported for CTB

    def test_raken_ctb_runner_routes_direct_workflow_with_vendor_settings(self) -> None:
        """確認 RAKEN/CTB runner 傳入 Vendor lead days 設定並回報進度與警告。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "input" / "RAKEN CTB.xlsx"
            source.parent.mkdir(parents=True)
            source.touch()
            context = RunContext(
                name="RAKEN", input_dir=source.parent, out_dir=root / "output" / "RAKEN",
                dps_mode="merge_all", pp_mode="first_valid", dps_pp_dps_weeks_ahead=2,
                dps_pp_dps_weeks_source="test", dps_pp_late_dps_mode="drop",
                dps_drop_zero_total_rows=True, dps_trim_trailing_zero_dates=True,
            )
            args = _run_args(root, raken_mode="ctb")
            progress = _Progress(3)
            lead_days = {"CNV100": 14}
            info = {
                "source": source, "groups": 1, "demand_rows": 1, "eta_rows": 1,
                "balance_rows": 1, "periods": 3, "generated_eta_rows": 1,
                "vendor_codes": ("CNV100",), "warnings": ("synthetic warning",),
            }

            def generate(*_args, **kwargs):
                kwargs["eta_progress_callback"]()
                return info

            with (
                patch("buyer_reports.runner.find_raken_ctb_workbook", return_value=source) as find_input,
                patch("buyer_reports.runner._ctb_eta_settings_for_context", return_value={
                    "lead_days_by_supplier_site": lead_days,
                    "default_lead_days": 7,
                }) as get_settings,
                patch("buyer_reports.runner.generate_direct_raken_ctb", side_effect=generate) as generate_ctb,
                patch("buyer_reports.runner.log"),
                patch("buyer_reports.runner.warn") as warn,
            ):
                result = run_ctb_report(args, context, progress)

        self.assertTrue(result["ok"])
        self.assertEqual(result["output"], context.out_dir / "CTB.xlsx")
        self.assertEqual(result["eta_output"], context.out_dir / "ETA.xlsx")
        find_input.assert_called_once_with(context.input_dir)
        get_settings.assert_called_once_with(args, context)
        self.assertEqual(generate_ctb.call_args.args[0], source)
        self.assertEqual(generate_ctb.call_args.kwargs["lead_days_by_vendor_code"], lead_days)
        self.assertEqual(generate_ctb.call_args.kwargs["default_lead_days"], 7)
        self.assertEqual(len(progress.steps), 3)
        warn.assert_called_once()  # generator warning is surfaced to the run summary

    def test_direct_ctb_runner_failures_report_stale_output_state(self) -> None:
        """確認 AVTC/RAKEN CTB 執行失敗時會回報是否存在舊輸出檔。"""
        cases = (
            ("AVTC", "avtc_mode", "ctb", "find_optional_ctb_template_workbook", None, True),
            ("RAKEN", "raken_mode", "ctb", "find_raken_ctb_workbook", SystemExit("bad RAKEN CTB"), False),
        )
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            for name, mode_attr, mode_value, finder, finder_result, create_stale in cases:
                with self.subTest(customer=name):
                    output_dir = root / "output" / name
                    output_dir.mkdir(parents=True, exist_ok=True)
                    output = output_dir / "CTB.xlsx"
                    if create_stale:
                        output.touch()
                    context = RunContext(
                        name=name, input_dir=root / "input" / name / "CTB", out_dir=output_dir,
                        dps_mode="first_valid", pp_mode="first_valid", dps_pp_dps_weeks_ahead=2,
                        dps_pp_dps_weeks_source="test", dps_pp_late_dps_mode="drop",
                        dps_drop_zero_total_rows=False, dps_trim_trailing_zero_dates=False,
                    )
                    args = _run_args(root)
                    setattr(args, mode_attr, mode_value)
                    progress = _Progress(3)
                    finder_patch = (
                        patch(f"buyer_reports.runner.{finder}", return_value=finder_result)
                        if finder_result is None
                        else patch(f"buyer_reports.runner.{finder}", side_effect=finder_result)
                    )
                    with (
                        finder_patch,
                        patch("buyer_reports.runner._ctb_eta_settings_for_context", return_value={}),
                        patch("buyer_reports.runner.warn"),
                    ):
                        result = run_ctb_report(args, context, progress)

                    self.assertFalse(result["ok"])
                    self.assertEqual(result["stale_output"], create_stale)
                    self.assertEqual(len(progress.steps), 3)

    def test_failed_dps_pp_gates_ctb_to_avoid_using_a_stale_output(self) -> None:
        """確認 DPS+PP 失敗時會停止後續 CTB，避免沿用過期結果。"""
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

    def test_no_inputs_returns_failure_and_all_skipped_tasks_return_success(self) -> None:
        """確認沒有輸入時整體執行失敗，而所有工作都明確略過時回報成功。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            args = _run_args(root)
            args.sheet_config_loaded = False
            with (
                patch("buyer_reports.runner.setup_run_log", return_value=()),
                patch("buyer_reports.runner.log"),
                patch("buyer_reports.runner.warn"),
            ):
                self.assertFalse(run_reports(args))

                context = RunContext(
                    name="RAKEN",
                    input_dir=root / "input" / "RAKEN" / "DPS_PP",
                    out_dir=root / "output" / "RAKEN" / "DPS_PP",
                    dps_mode="merge_all",
                    pp_mode="first_valid",
                    dps_pp_dps_weeks_ahead=2,
                    dps_pp_dps_weeks_source="test",
                    dps_pp_late_dps_mode="drop",
                    dps_drop_zero_total_rows=True,
                    dps_trim_trailing_zero_dates=True,
                )
                args.skip_dps = args.skip_pp = args.skip_dps_pp = args.skip_ctb = True
                with (
                    patch("buyer_reports.runner.build_run_contexts", return_value=[context]),
                    patch("buyer_reports.runner.prepare_ctb_eta_settings"),
                    patch("buyer_reports.runner.Progress", side_effect=lambda total: _Progress(total)),
                ):
                    self.assertTrue(run_reports(args))

    def test_startup_cancelled_stops_before_report_tasks(self) -> None:
        """確認啟動設定階段取消後，不會開始執行報表工作。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            context = RunContext(
                name="RAKEN",
                input_dir=root / "input" / "RAKEN" / "DPS_PP",
                out_dir=root / "output" / "RAKEN" / "DPS_PP",
                dps_mode="merge_all",
                pp_mode="first_valid",
                dps_pp_dps_weeks_ahead=2,
                dps_pp_dps_weeks_source="test",
                dps_pp_late_dps_mode="drop",
                dps_drop_zero_total_rows=True,
                dps_trim_trailing_zero_dates=True,
            )
            args = _run_args(root)
            with (
                patch("buyer_reports.runner.build_run_contexts", return_value=[context]),
                patch("buyer_reports.runner.setup_run_log", return_value=()),
                patch("buyer_reports.runner.prepare_ctb_eta_settings", side_effect=lambda a, _c: setattr(a, "startup_cancelled", True)),
                patch("buyer_reports.runner.log"),
                patch("buyer_reports.runner.run_dps_report") as run_dps,
            ):
                self.assertTrue(run_reports(args))

        run_dps.assert_not_called()

    def test_full_dps_pp_workflow_runs_enabled_tasks_and_passes_cutoff_to_ctb(self) -> None:
        """確認 DPS/PP 工作流程依序執行，並把 DPS 截止日傳給 CTB runner。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            context = RunContext(
                name="AVTC", input_dir=root / "input" / "AVTC" / "DPS_PP",
                out_dir=root / "output" / "AVTC" / "DPS_PP", dps_mode="first_valid",
                pp_mode="first_valid", dps_pp_dps_weeks_ahead=5, dps_pp_dps_weeks_source="test",
                dps_pp_late_dps_mode="merge_to_cutoff", dps_drop_zero_total_rows=False,
                dps_trim_trailing_zero_dates=False,
            )
            args = _run_args(root)
            args.customers[0]["name"] = "AVTC"
            args.avtc_mode = "dps-pp"
            cutoff = dt.date(2026, 6, 12)
            dps_result = {"customer": "AVTC", "kind": "DPS", "ok": True, "output": root / "DPS.xlsx"}
            pp_result = {"customer": "AVTC", "kind": "PP", "ok": True, "output": root / "PP.xlsx"}
            dps_pp_result = {"customer": "AVTC", "kind": "DPS+PP", "ok": True, "output": root / "DPS+PP.xlsx", "dps_cutoff_end": cutoff}
            ctb_result = {"customer": "AVTC", "kind": "CTB", "ok": True, "output": root / "CTB.xlsx"}
            with (
                patch("buyer_reports.runner.build_run_contexts", return_value=[context]),
                patch("buyer_reports.runner.setup_run_log", return_value=()),
                patch("buyer_reports.runner.prepare_ctb_eta_settings"),
                patch("buyer_reports.runner._ctb_task_enabled_for_context", return_value=True),
                patch("buyer_reports.runner.Progress", side_effect=lambda total: _Progress(total)),
                patch("buyer_reports.runner.log"),
                patch("buyer_reports.runner.run_dps_report", return_value=dps_result) as run_dps,
                patch("buyer_reports.runner.run_pp_report", return_value=pp_result) as run_pp,
                patch("buyer_reports.runner.run_dps_pp_report", return_value=dps_pp_result) as run_dps_pp,
                patch("buyer_reports.runner.run_ctb_report", return_value=ctb_result) as run_ctb,
            ):
                success = run_reports(args)

        self.assertTrue(success)
        run_dps.assert_called_once()
        run_pp.assert_called_once()
        run_dps_pp.assert_called_once()
        self.assertEqual(run_ctb.call_args.kwargs["dps_cutoff_end"], cutoff)

    def test_single_dps_runner_reports_success_and_uses_compare_when_requested(self) -> None:
        """確認單一 DPS runner 能成功產出，且 compare 選項會觸發比對。"""
        from buyer_reports.runner import run_dps_report

        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            args = _run_args(root)
            args.dps_sheet_keywords = ("DPS",)
            args.dps_part_number_headers = ("AVTC P/N",)
            args.compare = True
            source = root / "input" / "DPS.xlsx"
            source.parent.mkdir(parents=True)
            source.touch()
            context = RunContext(
                name="AVTC", input_dir=source.parent, out_dir=root / "output",
                dps_mode="first_valid", pp_mode="first_valid", dps_pp_dps_weeks_ahead=5,
                dps_pp_dps_weeks_source="test", dps_pp_late_dps_mode="drop",
                dps_drop_zero_total_rows=False, dps_trim_trailing_zero_dates=False,
            )
            with (
                patch("buyer_reports.runner.candidate_paths", return_value=[source]),
                patch("buyer_reports.runner.resolve_dps_tail_cutoff", return_value=None),
                patch("buyer_reports.runner.generate_dps", return_value={}) as generate,
                patch("buyer_reports.runner.log_single_dps_info"),
                patch("buyer_reports.runner.compare") as compare,
            ):
                result = run_dps_report(args, context, _Progress(2))

        self.assertTrue(result["ok"])
        self.assertEqual(result["source"], source)
        generate.assert_called_once()
        compare.assert_called_once()

    def test_merged_dps_runner_skips_compare_but_reports_success(self) -> None:
        """確認合併 DPS runner 可成功執行，並在 compare 不適用時發出警告。"""
        from buyer_reports.runner import run_dps_report

        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            args = _run_args(root)
            args.dps_sheet_keywords = ("DPS",)
            args.dps_part_number_headers = ("AVTC P/N",)
            args.compare = True
            source = root / "DPS.xlsx"
            source.touch()
            context = RunContext(
                name="RAKEN", input_dir=root, out_dir=root / "output",
                dps_mode="merge_all", pp_mode="first_valid", dps_pp_dps_weeks_ahead=2,
                dps_pp_dps_weeks_source="test", dps_pp_late_dps_mode="drop",
                dps_drop_zero_total_rows=True, dps_trim_trailing_zero_dates=True,
            )
            with (
                patch("buyer_reports.runner.candidate_paths", return_value=[source]),
                patch("buyer_reports.runner.resolve_dps_tail_cutoff_for_paths", return_value=None),
                patch("buyer_reports.runner.generate_merged_dps", return_value={}) as generate,
                patch("buyer_reports.runner.log_merged_dps_info"),
                patch("buyer_reports.runner.warn") as warn,
            ):
                result = run_dps_report(args, context, _Progress(2))

        self.assertTrue(result["ok"])
        generate.assert_called_once()
        warn.assert_called_once()

    def test_report_runners_return_actionable_failure_and_stale_output_flag(self) -> None:
        """確認 DPS/PP 找不到來源時會回傳可讀錯誤及舊輸出檔狀態。"""
        from buyer_reports.runner import run_dps_report, run_pp_report

        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            args = _run_args(root)
            args.dps_sheet_keywords = ("DPS",)
            args.dps_part_number_headers = ("AVTC P/N",)
            args.pp_sheet_keywords = ("PP",)
            args.pp_part_number_field_keywords = ("Part Number",)
            context = RunContext(
                name="", input_dir=root / "missing", out_dir=root / "output",
                dps_mode="first_valid", pp_mode="merge_all", dps_pp_dps_weeks_ahead=5,
                dps_pp_dps_weeks_source="test", dps_pp_late_dps_mode="drop",
                dps_drop_zero_total_rows=False, dps_trim_trailing_zero_dates=False,
            )
            context.out_dir.mkdir(parents=True)
            dps_out = context.out_dir / "DPS整理後.xlsx"
            dps_out.touch()
            with (
                patch("buyer_reports.runner.candidate_paths", side_effect=SystemExit("missing input")),
                patch("buyer_reports.runner.warn"),
            ):
                dps_result = run_dps_report(args, context, _Progress(2))
                pp_result = run_pp_report(args, context, _Progress(2))

        self.assertFalse(dps_result["ok"])
        self.assertEqual(dps_result["error"], "missing input")
        self.assertTrue(dps_result["stale_output"])
        self.assertFalse(pp_result["ok"])
        self.assertEqual(pp_result["error"], "missing input")

    def test_pp_runner_handles_flat_workbook_summary_and_compare(self) -> None:
        """確認 PP runner 能處理平面工作表摘要，並依設定執行 compare。"""
        from buyer_reports.runner import run_pp_report

        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            args = _run_args(root)
            args.pp_sheet_keywords = ("PP",)
            args.pp_part_number_field_keywords = ("Part Number",)
            args.compare = True
            source = root / "PP.xlsx"
            source.touch()
            context = RunContext(
                name="AVTC", input_dir=root, out_dir=root / "output",
                dps_mode="first_valid", pp_mode="first_valid", dps_pp_dps_weeks_ahead=5,
                dps_pp_dps_weeks_source="test", dps_pp_late_dps_mode="drop",
                dps_drop_zero_total_rows=False, dps_trim_trailing_zero_dates=False,
            )
            info = {
                "source": source, "layout_sheet": "PP Data", "source_format": "flat",
                "cache_source_sheet": "PP Data", "records": 1, "part_number_field": "Part Number",
                "base_on_model_rows": 0, "base_on_model_duplicate_display_rows": 0,
                "report_date": None, "base_year": "26", "start_week": 27, "layout_found": True,
                "historical_cache_periods": [], "total_start_label": "WK27", "total_periods": ["WK27"],
                "hidden_source_periods": [], "plan_filter_applied": False, "plan_rows": 1,
                "plan": "Production Input", "periods": ["WK27"], "rows": 1,
                "dropped_zero": 0, "grand_total": 5, "refreshed_date": None,
                "refreshed_by": "", "cache_part": "無（非樞紐表）", "pivot_table": "",
            }
            with (
                patch("buyer_reports.runner.candidate_paths", return_value=[source]),
                patch("buyer_reports.runner.generate_pp", return_value=info),
                patch("buyer_reports.runner.log"),
                patch("buyer_reports.runner.compare") as compare,
            ):
                result = run_pp_report(args, context, _Progress(2))

        self.assertTrue(result["ok"])
        self.assertEqual(result["kind"], "PP")
        compare.assert_called_once()

    def test_dps_pp_runner_passes_selected_settings_and_returns_cutoff(self) -> None:
        """確認 DPS+PP runner 傳遞選定設定，並回傳產生的 DPS 截止日。"""
        from buyer_reports.runner import run_dps_pp_report

        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            args = _run_args(root)
            args.dps_pp_current_week = "auto"
            args.dps_sheet_keywords = ("DPS",)
            args.dps_part_number_headers = ("AVTC P/N",)
            args.pp_sheet_keywords = ("PP",)
            args.pp_part_number_field_keywords = ("Part Number",)
            dps = root / "DPS.xlsx"
            pp = root / "PP.xlsx"
            dps.touch()
            pp.touch()
            cutoff_end = dt.date(2026, 6, 19)
            info = {
                "dps_sources": [dps], "dps_source_details": [], "skipped_dps": [],
                "dps_dropped_zero_rows": [], "dps_trimmed_trailing_zero_dates": [],
                "pp_source": pp, "pp_sheet": "PP Data", "pp_part_number_field": "Part Number",
                "pp_base_on_model_rows": 0, "pp_source_format": "flat", "pp_records": 2,
                "pp_plan_rows": 2, "current_week_auto": True,
                "current_week_base_date": dt.date(2026, 6, 13), "current_date": dt.date(2026, 6, 12),
                "current_week_range": (dt.date(2026, 6, 13), dt.date(2026, 6, 19)),
                "current_week_year": 2026, "current_week": 24, "dps_cutoff_week": 25,
                "dps_cutoff_range": (dt.date(2026, 6, 13), cutoff_end), "pp_start_week": 26,
                "pp_periods": ["WK26"], "dps_late_total": 0, "dps_late_mode": "drop",
                "bom_found": False, "bom_count": 0, "rows": 1, "dps_dates": 2, "grand_total": 9,
            }
            context = RunContext(
                name="RAKEN", input_dir=root, out_dir=root / "output", dps_mode="merge_all",
                pp_mode="first_valid", dps_pp_dps_weeks_ahead=3,
                dps_pp_dps_weeks_source="configured for test", dps_pp_late_dps_mode="drop",
                dps_drop_zero_total_rows=True, dps_trim_trailing_zero_dates=True,
            )
            with (
                patch("buyer_reports.runner.candidate_paths", side_effect=[[dps], [pp]]),
                patch("buyer_reports.runner.generate_dps_pp", return_value=info) as generate,
                patch("buyer_reports.runner.log"),
            ):
                result = run_dps_pp_report(args, context, _Progress(2))

        self.assertTrue(result["ok"])
        self.assertEqual(result["dps_cutoff_end"], cutoff_end)
        self.assertEqual(generate.call_args.kwargs["dps_weeks_ahead"], 3)
        self.assertEqual(generate.call_args.kwargs["late_dps_mode"], "drop")

    def test_dps_pp_runner_rejects_invalid_current_week_before_generation(self) -> None:
        """確認目前週別格式錯誤時會回報失敗，且不呼叫 DPS+PP 產生器。"""
        from buyer_reports.runner import run_dps_pp_report

        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            args = _run_args(root)
            args.dps_pp_current_week = "next week"
            context = RunContext(
                name="AVTC", input_dir=root, out_dir=root / "output", dps_mode="first_valid",
                pp_mode="first_valid", dps_pp_dps_weeks_ahead=5, dps_pp_dps_weeks_source="test",
                dps_pp_late_dps_mode="merge_to_cutoff", dps_drop_zero_total_rows=False,
                dps_trim_trailing_zero_dates=False,
            )
            with (
                patch("buyer_reports.runner.candidate_paths", return_value=[root / "input.xlsx"]),
                patch("buyer_reports.runner.generate_dps_pp") as generate,
                patch("buyer_reports.runner.warn"),
            ):
                result = run_dps_pp_report(args, context)

        self.assertFalse(result["ok"])
        self.assertIn("invalid literal", result["error"])
        generate.assert_not_called()


class RunnerMainTests(unittest.TestCase):
    @staticmethod
    def _sheet_config(root: Path) -> dict:
        """建立 main 測試所需的工作表辨識設定與客戶預設值。"""
        return {
            "path": root / "buyer_reports.ini",
            "loaded": False,
            "dps_sheet_keywords": ("DPS",),
            "pp_sheet_keywords": ("PP", "Data"),
            "dps_part_number_headers": ("AVTC P/N",),
            "pp_part_number_field_keywords": ("Part Number",),
            "customers": [{
                "name": "AVTC", "dps_mode": "first_valid", "pp_mode": "first_valid",
                "dps_pp_dps_weeks_ahead": 5, "dps_pp_late_dps_mode": "merge_to_cutoff",
                "dps_drop_zero_total_rows": False, "dps_trim_trailing_zero_dates": False,
            }],
        }

    def test_main_defaults_modes_and_returns_report_success(self) -> None:
        """確認 main 載入設定後套用預設模式，並將成功結果轉成 exit code 0。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            with (
                patch("buyer_reports.runner.project_root", return_value=root),
                patch("buyer_reports.runner.prevent_temp_execution"),
                patch("buyer_reports.runner.load_sheet_detection_config", return_value=self._sheet_config(root)),
                patch("buyer_reports.runner.run_reports", return_value=True) as run,
                patch("buyer_reports.runner.close_run_log"),
                patch("buyer_reports.runner.pause_for_windows_exe"),
            ):
                code = main(["--quiet", "--no-pause"])

        self.assertEqual(code, 0)
        self.assertEqual(run.call_args.args[0].avtc_mode, "dps-pp")
        self.assertEqual(run.call_args.args[0].raken_mode, "dps-pp")

    def test_main_maps_interrupt_and_unexpected_exceptions_to_exit_codes(self) -> None:
        """確認 main 將使用者中斷與未預期例外轉成不同結束碼並記錄錯誤。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            with ExitStack() as stack:
                stack.enter_context(patch("buyer_reports.runner.project_root", return_value=root))
                stack.enter_context(patch("buyer_reports.runner.prevent_temp_execution"))
                stack.enter_context(patch("buyer_reports.runner.load_sheet_detection_config", return_value=self._sheet_config(root)))
                stack.enter_context(patch("buyer_reports.runner.close_run_log"))
                stack.enter_context(patch("buyer_reports.runner.pause_for_windows_exe"))
                stack.enter_context(patch("buyer_reports.runner.run_reports", side_effect=KeyboardInterrupt))
                warn = stack.enter_context(patch("buyer_reports.runner.warn"))
                interrupted = main(["--quiet", "--no-pause"])
            with ExitStack() as stack:
                stack.enter_context(patch("buyer_reports.runner.project_root", return_value=root))
                stack.enter_context(patch("buyer_reports.runner.prevent_temp_execution"))
                stack.enter_context(patch("buyer_reports.runner.load_sheet_detection_config", return_value=self._sheet_config(root)))
                stack.enter_context(patch("buyer_reports.runner.close_run_log"))
                stack.enter_context(patch("buyer_reports.runner.pause_for_windows_exe"))
                stack.enter_context(patch("buyer_reports.runner.run_reports", side_effect=RuntimeError("broken run")))
                warn_error = stack.enter_context(patch("buyer_reports.runner.warn"))
                trace = stack.enter_context(patch("buyer_reports.runner.write_traceback"))
                failed = main(["--quiet", "--no-pause"])

        self.assertEqual(interrupted, 130)
        warn.assert_called_once()
        self.assertEqual(failed, 1)
        warn_error.assert_called_once()
        trace.assert_called_once()


if __name__ == "__main__":
    unittest.main()
