from __future__ import annotations

import queue
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from buyer_reports.gui import BuyerReportsApp
from buyer_reports.source_check import SourceCheck


class _Root:
    def __init__(self) -> None:
        self.callbacks = []

    def after(self, delay: int, callback) -> None:
        self.callbacks.append((delay, callback))


class _ProgressWidget:
    def __init__(self) -> None:
        self.configuration = []

    def configure(self, **kwargs) -> None:
        self.configuration.append(kwargs)


class _StringVariable:
    def __init__(self) -> None:
        self.value = None

    def set(self, value: str) -> None:
        self.value = value


class _MessageWidget:
    def __init__(self) -> None:
        self.configuration = []

    def winfo_exists(self) -> bool:
        return True

    def configure(self, **kwargs) -> None:
        self.configuration.append(kwargs)


class _Button:
    def __init__(self) -> None:
        self.configuration = []

    def configure(self, **kwargs) -> None:
        self.configuration.append(kwargs)


class GuiWorkerTests(unittest.TestCase):
    def test_poll_events_updates_progress_and_dispatches_log_and_completion(self) -> None:
        app = BuyerReportsApp.__new__(BuyerReportsApp)
        app.events = queue.Queue()
        app.root = _Root()
        app.progress = _ProgressWidget()
        app.percent_var = _StringVariable()
        app.stage_var = _StringVariable()
        app.events.put(("log", "reading workbook"))
        app.events.put(("progress", "讀取來源", 1, 4))
        app.events.put(("done", 0, ""))

        with patch.object(app, "_append_log") as append_log, patch.object(app, "_show_finished") as finished:
            app._poll_events()

        append_log.assert_called_once_with("reading workbook")
        finished.assert_called_once_with(0, "")
        self.assertEqual(app.progress.configuration, [{"maximum": 4, "value": 1}])
        self.assertEqual(app.percent_var.value, "25%")
        self.assertEqual(app.stage_var.value, "讀取來源")
        self.assertEqual(app.root.callbacks[0][0], 100)

    def test_checks_error_event_becomes_blocking_source_check(self) -> None:
        app = BuyerReportsApp.__new__(BuyerReportsApp)
        app.events = queue.Queue()
        app.root = _Root()
        app.events.put(("checks-error", "invalid workbook"))

        with patch.object(app, "_receive_checks") as receive:
            app._poll_events()

        checks = receive.call_args.args[0]
        self.assertEqual(checks, (SourceCheck("check", "輸入檢查", "error", "invalid workbook"),))
        self.assertTrue(checks[0].blocks_run)

    def test_worker_passes_selected_mode_and_always_resets_callbacks(self) -> None:
        app = BuyerReportsApp.__new__(BuyerReportsApp)
        app.events = queue.Queue()
        app.customer = "AVTC"
        app.mode = "ctb"
        with (
            patch("buyer_reports.gui.set_runtime_callbacks") as set_callbacks,
            patch("buyer_reports.gui.runner.main", return_value=0) as main,
        ):
            app._run_worker()

        main.assert_called_once_with(["--customer", "AVTC", "--quiet", "--avtc-mode", "ctb"], gui_mode=True)
        self.assertEqual(app.events.get_nowait(), ("done", 0))
        self.assertEqual(set_callbacks.call_count, 2)
        set_callbacks.assert_called_with()

    def test_input_output_folders_follow_customer_and_selected_mode(self) -> None:
        app = BuyerReportsApp.__new__(BuyerReportsApp)
        app.input_root = Path("/project/input")
        app.output_root = Path("/project/output")
        app.customer = "RAKEN"
        app.mode = "ctb"

        self.assertEqual(app._input_folder(), Path("/project/input/RAKEN/CTB"))
        self.assertEqual(app._output_folder(), Path("/project/output/RAKEN/CTB"))
        app.customer = "AVTC"
        app.mode = "dps-pp"
        self.assertEqual(app._input_folder(), Path("/project/input/AVTC/DPS_PP"))
        self.assertEqual(app._output_folder(), Path("/project/output/AVTC/DPS_PP"))

    def test_copy_input_files_accepts_excel_and_reports_rejected_files(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source_dir = root / "source"
            source_dir.mkdir()
            (source_dir / "good.xlsx").write_text("workbook", encoding="utf-8")
            (source_dir / "SECOND.XLSX").write_text("workbook", encoding="utf-8")
            (source_dir / "~$locked.xlsx").write_text("lock", encoding="utf-8")
            (source_dir / "notes.txt").write_text("text", encoding="utf-8")

            app = BuyerReportsApp.__new__(BuyerReportsApp)
            app.input_root = root / "input"
            app.customer = "AVTC"
            app.mode = "dps-pp"
            app.check_message = _MessageWidget()
            with patch.object(app, "_start_source_check") as check:
                app._copy_input_files([source_dir])
            copied = app._input_folder()
            self.assertEqual({path.name for path in copied.iterdir()}, {"good.xlsx", "SECOND.XLSX"})
            check.assert_called_once()
            self.assertIn("略過不支援檔案", app.check_message.configuration[-1]["text"])
            self.assertIn("~$locked.xlsx", app.check_message.configuration[-1]["text"])

    def test_received_source_checks_enable_run_only_when_no_blocking_items(self) -> None:
        app = BuyerReportsApp.__new__(BuyerReportsApp)
        app.check_frame = type("Frame", (), {"winfo_children": lambda _self: ()})()
        app.rescan_button = _Button()
        app.check_message = _MessageWidget()
        checks = (SourceCheck("dps", "DPS", "ok", "valid"),)
        with (
            patch.object(app, "_render_checks"),
            patch.object(app, "_set_start_button_state") as set_state,
            patch.object(app, "_set_check_message") as set_message,
        ):
            app._receive_checks(checks)

        self.assertEqual(app.checks, checks)
        set_state.assert_called_once_with(True)
        self.assertIn("完成", set_message.call_args.args[0])
        self.assertEqual(app.rescan_button.configuration[-1], {"state": "normal"})

        blocked = (SourceCheck("dps", "DPS", "error", "invalid"),)
        with (
            patch.object(app, "_render_checks"),
            patch.object(app, "_set_start_button_state") as set_blocked,
            patch.object(app, "_set_check_message") as set_blocked_message,
        ):
            app._receive_checks(blocked)
        set_blocked.assert_called_once_with(False)
        self.assertIn("未通過", set_blocked_message.call_args.args[0])


if __name__ == "__main__":
    unittest.main()
