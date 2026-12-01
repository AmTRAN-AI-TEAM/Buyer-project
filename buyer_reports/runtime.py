"""Execution-time logging, progress reporting, and platform guards.

The public functions are re-exported by :mod:`buyer_reports.common` for
backward compatibility.  Keeping their state here prevents workbook and
configuration helpers from carrying terminal/GUI runtime concerns.
"""

from __future__ import annotations

import os
import sys
import tempfile
from pathlib import Path
from typing import Callable

try:
    from tqdm import tqdm
except ImportError:  # pragma: no cover - requirements installs tqdm
    tqdm = None


_LOG_QUIET = False
_LOG_FILES = []
_PROGRESS_BAR = None
_RUNTIME_LOG_CALLBACK: Callable[[str], None] | None = None
_RUNTIME_PROGRESS_CALLBACK: Callable[[str, int, int], None] | None = None


def set_log_quiet(enabled: bool) -> None:
    global _LOG_QUIET
    _LOG_QUIET = enabled


def set_runtime_callbacks(
    *,
    log_callback: Callable[[str], None] | None = None,
    progress_callback: Callable[[str, int, int], None] | None = None,
) -> None:
    """Send runtime messages to an optional desktop interface."""
    global _RUNTIME_LOG_CALLBACK, _RUNTIME_PROGRESS_CALLBACK
    _RUNTIME_LOG_CALLBACK = log_callback
    _RUNTIME_PROGRESS_CALLBACK = progress_callback


def _send_runtime_log(message: str) -> None:
    callback = _RUNTIME_LOG_CALLBACK
    if callback is None:
        return
    try:
        callback(message)
    except Exception:  # pragma: no cover - UI callback must not stop a run
        return


def _send_runtime_progress(label: str, current: int, total: int) -> None:
    callback = _RUNTIME_PROGRESS_CALLBACK
    if callback is None:
        return
    try:
        callback(label, current, total)
    except Exception:  # pragma: no cover - UI callback must not stop a run
        return


def log(message: str = "") -> None:
    if not _LOG_QUIET:
        if _PROGRESS_BAR is not None:
            _PROGRESS_BAR.write(message)
        else:
            print(message, flush=True)
    _send_runtime_log(message)
    for log_file in _LOG_FILES:
        log_file.write(message + "\n")
        log_file.flush()


def warn(message: str) -> None:
    text = f"[警告] {message}"
    if _PROGRESS_BAR is not None:
        _PROGRESS_BAR.write(text, file=sys.stderr)
    else:
        print(text, file=sys.stderr, flush=True)
    _send_runtime_log(text)
    for log_file in _LOG_FILES:
        log_file.write(text + "\n")
        log_file.flush()


class Progress:
    def __init__(self, total: int):
        self.total = total
        self.bar = None
        self.current = 0

    def __enter__(self):
        global _PROGRESS_BAR
        _send_runtime_progress("", 0, self.total)
        if (
            _RUNTIME_PROGRESS_CALLBACK is None
            and tqdm is not None
            and not _LOG_QUIET
            and self.total > 0
            and sys.stdout.isatty()
        ):
            self.bar = tqdm(
                total=self.total,
                desc="Buyer Reports",
                unit="step",
                dynamic_ncols=True,
                leave=True,
            )
            _PROGRESS_BAR = self.bar
        return self

    def step(self, label: str) -> None:
        self.current += 1
        _send_runtime_progress(label, self.current, self.total)
        if self.bar is not None:
            self.bar.set_description_str(label)
            self.bar.update(1)

    def __exit__(self, exc_type, exc, tb):
        global _PROGRESS_BAR
        if self.bar is not None:
            self.bar.close()
        _PROGRESS_BAR = None


def is_frozen_app() -> bool:
    return bool(getattr(sys, "frozen", False))


def project_root() -> Path:
    if is_frozen_app():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def resource_root() -> Path:
    """Return the root used for bundled read-only resources.

    In recent PyInstaller onedir builds, data files are placed below the
    executable's ``_internal`` directory and exposed through ``sys._MEIPASS``.
    User-managed files such as ``input`` and ``output`` intentionally continue
    to use :func:`project_root`.
    """
    if is_frozen_app():
        bundled_root = getattr(sys, "_MEIPASS", None)
        if bundled_root:
            return Path(bundled_root).resolve()
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def running_from_windows_temp() -> bool:
    if not is_frozen_app() or not sys.platform.startswith("win"):
        return False
    exe_path = Path(sys.executable)
    temp_paths = {
        tempfile.gettempdir(),
        os.environ.get("TEMP", ""),
        os.environ.get("TMP", ""),
    }
    return any(
        temp and path_is_under(exe_path, Path(temp))
        for temp in temp_paths
    )


def path_is_under(path: Path, parent: Path) -> bool:
    try:
        path.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def show_windows_error(title: str, message: str) -> None:
    if not sys.platform.startswith("win"):
        return
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(None, message, title, 0x10)
    except Exception:
        pass


def prevent_temp_execution() -> None:
    if not running_from_windows_temp():
        return
    message = (
        "BuyerReports.exe 目前看起來是從 Windows 暫存資料夾執行。\n\n"
        "常見原因是直接在 release.zip 壓縮檔裡雙擊執行檔。\n"
        "請先右鍵 release.zip 選擇「全部解壓縮」，再到解壓後的 "
        "BuyerReports 資料夾內執行 BuyerReports.exe。\n\n"
        "若仍被 Microsoft Defender SmartScreen 阻擋，請確認檔案來源可信後，"
        "點「更多資訊」再點「仍要執行」。"
    )
    show_windows_error("Buyer Reports 需要先解壓縮", message)
    raise SystemExit(message.replace("\n", " "))


def setup_run_log(out_dirs: Path | list[Path] | tuple[Path, ...]) -> tuple[Path, ...]:
    global _LOG_FILES
    close_run_log()
    if isinstance(out_dirs, Path):
        dirs = [out_dirs]
    else:
        dirs = list(out_dirs)

    log_paths = []
    seen = set()
    for out_dir in dirs:
        log_path = out_dir / "log"
        key = log_path.resolve()
        if key in seen:
            continue
        seen.add(key)
        out_dir.mkdir(parents=True, exist_ok=True)
        _LOG_FILES.append(log_path.open("w", encoding="utf-8"))
        log_paths.append(log_path)
    return tuple(log_paths)


def close_run_log() -> None:
    global _LOG_FILES
    for log_file in _LOG_FILES:
        log_file.close()
    _LOG_FILES = []


def write_traceback(detail: str) -> None:
    if _LOG_FILES:
        for log_file in _LOG_FILES:
            log_file.write("\n--- traceback ---\n")
            log_file.write(detail)
            log_file.flush()
    else:
        print(detail, file=sys.stderr)


def pause_for_windows_exe(enabled: bool) -> None:
    if not enabled:
        return
    try:
        input("\n按 Enter 關閉視窗...")
    except (EOFError, OSError, RuntimeError):
        pass
