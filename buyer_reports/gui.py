"""Tkinter desktop launcher for Buyer Reports on Linux and Windows."""

from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

from . import runner
from .common import project_root, set_runtime_callbacks


class BuyerReportsApp:
    """Small desktop workflow around the existing report runner.

    Excel processing stays in a worker thread.  Tk widgets are updated only by
    ``_poll_events`` on the main thread, so a large CTB workbook does not make
    the window appear frozen.
    """

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Buyer Reports 產生器")
        self.root.geometry("820x700")
        self.root.minsize(720, 600)
        self.root.protocol("WM_DELETE_WINDOW", self._close)

        self.project = project_root()
        self.input_root = self.project / "input"
        self.output_root = self.project / "output"
        self.events: queue.Queue[tuple] = queue.Queue()
        self.worker: threading.Thread | None = None
        self.running = False
        self.selection_widgets: list[ttk.Radiobutton] = []
        self.refresh_button: ttk.Button | None = None

        self.customer_var = tk.StringVar(value="AVTC")
        self.avtc_mode_var = tk.StringVar(value="dps-pp")
        self.source_status_var = tk.StringVar()
        self.input_path_var = tk.StringVar()
        self.output_path_var = tk.StringVar()
        self.stage_var = tk.StringVar(value="請選擇工廠與報表類型")

        self._build_ui()
        self._update_customer_view()
        self._refresh_sources()
        self.root.after(100, self._poll_events)

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        body = ttk.Frame(self.root, padding=22)
        body.grid(row=0, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(5, weight=1)

        ttk.Label(
            body,
            text="Buyer Reports 產生器",
            font=("TkDefaultFont", 20, "bold"),
        ).grid(row=0, column=0, sticky="w")
        ttk.Label(
            body,
            text="選擇工廠與報表類型後，按開始產生報表。輸入檔仍放在 input 對應資料夾。",
        ).grid(row=1, column=0, sticky="w", pady=(4, 16))

        customer_frame = ttk.LabelFrame(body, text="1. 選擇工廠", padding=12)
        customer_frame.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        for column in range(3):
            customer_frame.columnconfigure(column, weight=1)
        choices = (("AVTC", "AVTC"), ("RAKEN", "RAKEN"), ("全部執行", "all"))
        for column, (label, value) in enumerate(choices):
            widget = ttk.Radiobutton(
                customer_frame,
                text=label,
                value=value,
                variable=self.customer_var,
                command=self._update_customer_view,
            )
            widget.grid(row=0, column=column, sticky="w", padx=8, pady=4)
            self.selection_widgets.append(widget)

        self.mode_frame = ttk.LabelFrame(body, text="2. 選擇 AVTC 報表類型", padding=12)
        self.mode_frame.grid(row=3, column=0, sticky="ew", pady=(0, 10))
        self.mode_frame.columnconfigure(0, weight=1)
        self.mode_frame.columnconfigure(1, weight=1)
        widget = ttk.Radiobutton(
            self.mode_frame,
            text="DPS+PP 報表（DPS整理後、PP整理後、DPS+PP）",
            value="dps-pp",
            variable=self.avtc_mode_var,
            command=self._refresh_sources,
        )
        widget.grid(row=0, column=0, sticky="w", padx=8, pady=4)
        self.selection_widgets.append(widget)
        widget = ttk.Radiobutton(
            self.mode_frame,
            text="CTB / ETA 報表（使用 CTB 版型排程）",
            value="ctb",
            variable=self.avtc_mode_var,
            command=self._refresh_sources,
        )
        widget.grid(row=0, column=1, sticky="w", padx=8, pady=4)
        self.selection_widgets.append(widget)

        source_frame = ttk.LabelFrame(body, text="3. 輸入與輸出位置", padding=12)
        source_frame.grid(row=4, column=0, sticky="ew", pady=(0, 10))
        source_frame.columnconfigure(1, weight=1)
        ttk.Label(source_frame, text="本次輸入：").grid(row=0, column=0, sticky="nw", padx=(0, 8))
        ttk.Label(source_frame, textvariable=self.input_path_var).grid(row=0, column=1, sticky="w")
        ttk.Label(source_frame, text="輸出位置：").grid(row=1, column=0, sticky="nw", padx=(0, 8), pady=(5, 0))
        ttk.Label(source_frame, textvariable=self.output_path_var).grid(row=1, column=1, sticky="w", pady=(5, 0))
        ttk.Label(source_frame, textvariable=self.source_status_var).grid(
            row=2,
            column=0,
            columnspan=2,
            sticky="w",
            pady=(10, 0),
        )

        progress_frame = ttk.LabelFrame(body, text="執行進度", padding=12)
        progress_frame.grid(row=5, column=0, sticky="nsew", pady=(0, 10))
        progress_frame.columnconfigure(0, weight=1)
        progress_frame.rowconfigure(2, weight=1)
        ttk.Label(progress_frame, textvariable=self.stage_var).grid(row=0, column=0, sticky="w")
        self.progress = ttk.Progressbar(progress_frame, mode="determinate", maximum=1, value=0)
        self.progress.grid(row=1, column=0, sticky="ew", pady=(8, 10))
        self.log_text = tk.Text(progress_frame, height=12, wrap="word", state="disabled")
        self.log_text.grid(row=2, column=0, sticky="nsew")
        log_scroll = ttk.Scrollbar(progress_frame, orient="vertical", command=self.log_text.yview)
        log_scroll.grid(row=2, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=log_scroll.set)

        action_frame = ttk.Frame(body)
        action_frame.grid(row=6, column=0, sticky="ew")
        action_frame.columnconfigure(0, weight=1)
        self.refresh_button = ttk.Button(action_frame, text="重新掃描輸入", command=self._refresh_sources)
        self.refresh_button.grid(row=0, column=0, sticky="w")
        self.open_button = ttk.Button(action_frame, text="開啟 output", command=self._open_output)
        self.open_button.grid(row=0, column=1, padx=(8, 0))
        self.start_button = ttk.Button(action_frame, text="開始產生報表", command=self._start)
        self.start_button.grid(row=0, column=2, padx=(8, 0))

    @staticmethod
    def _xlsx_count(path: Path) -> int:
        if not path.is_dir():
            return 0
        return sum(
            1
            for item in path.iterdir()
            if item.is_file()
            and item.suffix.lower() == ".xlsx"
            and not item.name.startswith("~$")
        )

    def _selected_input_output(self) -> tuple[Path, Path]:
        customer = self.customer_var.get()
        mode = self.avtc_mode_var.get()
        if customer == "AVTC":
            folder = "CTB" if mode == "ctb" else "DPS_PP"
            return (
                self.input_root / "AVTC" / folder,
                self.output_root / "AVTC" / folder,
            )
        if customer == "RAKEN":
            return self.input_root / "RAKEN", self.output_root / "RAKEN"
        return self.input_root, self.output_root

    def _update_customer_view(self) -> None:
        customer = self.customer_var.get()
        if customer == "RAKEN":
            self.mode_frame.grid_remove()
        else:
            self.mode_frame.grid()
        self._refresh_sources()

    def _refresh_sources(self) -> None:
        customer = self.customer_var.get()
        mode = self.avtc_mode_var.get()
        if customer == "AVTC":
            input_path = self.input_root / "AVTC" / ("CTB" if mode == "ctb" else "DPS_PP")
            output_path = self.output_root / "AVTC" / ("CTB" if mode == "ctb" else "DPS_PP")
            count = self._xlsx_count(input_path)
            status = f"AVTC {('CTB' if mode == 'ctb' else 'DPS+PP')}：找到 {count} 個 Excel 檔"
        elif customer == "RAKEN":
            input_path = self.input_root / "RAKEN"
            output_path = self.output_root / "RAKEN"
            count = self._xlsx_count(input_path)
            status = f"RAKEN：找到 {count} 個 Excel 檔"
        else:
            input_path = self.input_root
            output_path = self.output_root
            avtc_count = self._xlsx_count(self.input_root / "AVTC" / ("CTB" if mode == "ctb" else "DPS_PP"))
            raken_count = self._xlsx_count(self.input_root / "RAKEN")
            count = avtc_count + raken_count
            status = f"全部執行：AVTC {avtc_count} 個、RAKEN {raken_count} 個 Excel 檔"

        self.input_path_var.set(str(input_path))
        self.output_path_var.set(str(output_path))
        self.source_status_var.set(status)
        if not self.running:
            self.start_button.configure(state="normal" if count else "disabled")

    def _append_log(self, message: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _set_running(self, running: bool) -> None:
        self.running = running
        state = "disabled" if running else "normal"
        self.start_button.configure(state=state)
        self.open_button.configure(state=state)
        for widget in self.selection_widgets:
            widget.configure(state=state)
        if self.refresh_button is not None:
            self.refresh_button.configure(state=state)

    def _start(self) -> None:
        if self.running:
            return
        customer = self.customer_var.get()
        mode = self.avtc_mode_var.get()
        if customer == "AVTC":
            input_path = self.input_root / "AVTC" / ("CTB" if mode == "ctb" else "DPS_PP")
            if not self._xlsx_count(input_path):
                messagebox.showwarning("缺少輸入檔", f"請先將 Excel 放入：\n{input_path}", parent=self.root)
                return
        elif customer == "RAKEN" and not self._xlsx_count(self.input_root / "RAKEN"):
            messagebox.showwarning(
                "缺少輸入檔",
                f"請先將 RAKEN Excel 放入：\n{self.input_root / 'RAKEN'}",
                parent=self.root,
            )
            return
        elif customer == "all":
            avtc_folder = self.input_root / "AVTC" / ("CTB" if mode == "ctb" else "DPS_PP")
            if not self._xlsx_count(avtc_folder) and not self._xlsx_count(self.input_root / "RAKEN"):
                messagebox.showwarning("缺少輸入檔", "AVTC 與 RAKEN 都找不到可處理的 Excel。", parent=self.root)
                return

        self._set_running(True)
        self.progress.configure(value=0, maximum=1)
        self.stage_var.set("正在啟動報表產生器…")
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")
        self.worker = threading.Thread(
            target=self._run_worker,
            args=(customer, mode),
            daemon=True,
        )
        self.worker.start()

    def _run_worker(self, customer: str, mode: str) -> None:
        def on_log(message: str) -> None:
            self.events.put(("log", message))

        def on_progress(label: str, current: int, total: int) -> None:
            self.events.put(("progress", label, current, total))

        set_runtime_callbacks(log_callback=on_log, progress_callback=on_progress)
        codes: list[int] = []
        try:
            if customer == "all":
                avtc_folder = self.input_root / "AVTC" / ("CTB" if mode == "ctb" else "DPS_PP")
                customers = tuple(
                    selected_customer
                    for selected_customer, available in (
                        ("AVTC", self._xlsx_count(avtc_folder)),
                        ("RAKEN", self._xlsx_count(self.input_root / "RAKEN")),
                    )
                    if available
                )
            else:
                customers = (customer,)
            for selected_customer in customers:
                argv = ["--customer", selected_customer, "--quiet"]
                if selected_customer == "AVTC":
                    argv.extend(["--avtc-mode", mode])
                code = runner.main(argv, gui_mode=True)
                codes.append(code)
            self.events.put(("done", 0 if codes and all(code == 0 for code in codes) else 1))
        except Exception as exc:  # noqa: BLE001 - show the error in the GUI
            self.events.put(("done", 1, str(exc)))
        finally:
            set_runtime_callbacks()

    def _poll_events(self) -> None:
        try:
            while True:
                event = self.events.get_nowait()
                kind = event[0]
                if kind == "log":
                    self._append_log(event[1])
                elif kind == "progress":
                    _kind, label, current, total = event
                    if total > 0:
                        self.progress.configure(maximum=total, value=current)
                    self.stage_var.set(label or "準備中…")
                elif kind == "done":
                    code = event[1]
                    error = event[2] if len(event) > 2 else ""
                    self._set_running(False)
                    self._refresh_sources()
                    if code == 0:
                        self.stage_var.set("完成")
                        messagebox.showinfo(
                            "Buyer Reports",
                            "報表已完成。\n\n可按「開啟 output」查看產出檔。",
                            parent=self.root,
                        )
                    else:
                        self.stage_var.set("執行失敗")
                        messagebox.showerror(
                            "Buyer Reports 執行失敗",
                            error or "請查看畫面紀錄及 output 對應資料夾的 log。",
                            parent=self.root,
                        )
        except queue.Empty:
            pass
        self.root.after(100, self._poll_events)

    def _open_output(self) -> None:
        _input_path, output_path = self._selected_input_output()
        if self.customer_var.get() == "all":
            output_path = self.output_root
        output_path.mkdir(parents=True, exist_ok=True)
        try:
            if sys.platform == "win32":
                os.startfile(str(output_path))
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(output_path)])
            else:
                subprocess.Popen(["xdg-open", str(output_path)])
        except Exception as exc:
            messagebox.showerror("無法開啟資料夾", str(exc), parent=self.root)

    def _close(self) -> None:
        if self.running:
            messagebox.showwarning("報表處理中", "目前仍在產出報表，請等待完成後再關閉。", parent=self.root)
            return
        self.root.destroy()


def main() -> int:
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        print(f"無法啟動圖形介面，改用終端機模式：{exc}", file=sys.stderr)
        return runner.main([])

    BuyerReportsApp(root)
    root.mainloop()
    return 0

