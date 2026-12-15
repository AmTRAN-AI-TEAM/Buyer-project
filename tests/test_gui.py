from __future__ import annotations

import queue
import unittest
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


if __name__ == "__main__":
    unittest.main()
