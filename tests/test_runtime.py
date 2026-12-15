from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from buyer_reports import runtime


class RuntimeTests(unittest.TestCase):
    def tearDown(self) -> None:
        runtime.close_run_log()
        runtime.set_runtime_callbacks()
        runtime.set_log_quiet(False)

    def test_progress_sends_start_and_increment_events_to_callback(self) -> None:
        events = []
        runtime.set_runtime_callbacks(
            progress_callback=lambda label, current, total: events.append((label, current, total)),
        )

        with runtime.Progress(2) as progress:
            progress.step("讀取來源")
            progress.step("寫入報表")

        self.assertEqual(events, [("", 0, 2), ("讀取來源", 1, 2), ("寫入報表", 2, 2)])
        self.assertEqual(progress.current, 2)

    def test_run_log_deduplicates_output_directories_and_records_traceback(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            output = Path(temp_dir) / "out"
            runtime.set_log_quiet(True)
            log_paths = runtime.setup_run_log([output, output])
            runtime.log("run started")
            runtime.write_traceback("sample traceback")
            runtime.close_run_log()

            self.assertEqual(log_paths, (output / "log",))
            contents = (output / "log").read_text(encoding="utf-8")

        self.assertIn("run started", contents)
        self.assertIn("--- traceback ---", contents)
        self.assertIn("sample traceback", contents)

    def test_path_is_under_handles_children_and_unrelated_paths(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            parent = Path(temp_dir) / "root"
            child = parent / "nested" / "file.xlsx"
            outside = Path(temp_dir) / "elsewhere.xlsx"
            child.parent.mkdir(parents=True)
            child.touch()
            outside.touch()

            self.assertTrue(runtime.path_is_under(child, parent))
            self.assertFalse(runtime.path_is_under(outside, parent))

    def test_callbacks_are_isolated_from_runtime_and_quiet_logs_still_reach_gui(self) -> None:
        messages = []
        runtime.set_runtime_callbacks(
            log_callback=lambda message: messages.append(message),
            progress_callback=lambda *_args: (_ for _ in ()).throw(RuntimeError("closed window")),
        )
        runtime.set_log_quiet(True)
        runtime.log("hidden from console")
        with runtime.Progress(1) as progress:
            progress.step("advance")

        self.assertEqual(messages, ["hidden from console"])
        self.assertEqual(progress.current, 1)

    def test_progress_bar_is_used_only_for_interactive_terminal(self) -> None:
        bar = Mock()
        with (
            patch.object(runtime.sys, "stdout", type("Tty", (), {"isatty": lambda _self: True})()),
            patch.object(runtime, "tqdm", return_value=bar) as tqdm,
        ):
            with runtime.Progress(2) as progress:
                progress.step("read")

        tqdm.assert_called_once()
        bar.set_description_str.assert_called_once_with("read")
        bar.update.assert_called_once_with(1)
        bar.close.assert_called_once()

    def test_frozen_resource_paths_and_temporary_execution_guard(self) -> None:
        with (
            patch.object(runtime.sys, "frozen", True, create=True),
            patch.object(runtime.sys, "executable", "/tmp/package/BuyerReports.exe"),
            patch.object(runtime.sys, "_MEIPASS", "/tmp/package/_internal", create=True),
            patch.object(runtime.sys, "platform", "win32"),
            patch("buyer_reports.runtime.tempfile.gettempdir", return_value="/tmp"),
            patch.dict("os.environ", {"TEMP": "/other-temp", "TMP": ""}),
            patch("buyer_reports.runtime.show_windows_error") as show_error,
        ):
            self.assertEqual(runtime.project_root(), Path("/tmp/package"))
            self.assertEqual(runtime.resource_root(), Path("/tmp/package/_internal"))
            self.assertTrue(runtime.running_from_windows_temp())
            with self.assertRaisesRegex(SystemExit, "請先右鍵 release.zip"):
                runtime.prevent_temp_execution()

        show_error.assert_called_once()


if __name__ == "__main__":
    unittest.main()
