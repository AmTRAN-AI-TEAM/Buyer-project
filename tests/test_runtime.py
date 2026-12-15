from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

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


if __name__ == "__main__":
    unittest.main()
