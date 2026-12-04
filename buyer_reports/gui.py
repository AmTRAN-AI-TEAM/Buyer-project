"""Themed desktop workflow for the Buyer Reports Windows executable."""

from __future__ import annotations

import os
import queue
import shutil
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Iterable

from . import runner
from .common import project_root, resource_root, set_runtime_callbacks
from .source_check import SourceCheck, check_sources

try:
    from PIL import Image, ImageOps, ImageTk
except ImportError:  # pragma: no cover - Pillow is installed by requirements.txt
    Image = ImageOps = ImageTk = None

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:  # pragma: no cover - optional on Linux development machines
    DND_FILES = None
    TkinterDnD = None


NAVY = "#123d63"
NAVY_DARK = "#0b2c4a"
GOLD = "#b47a24"
CREAM = "#fff8ed"
PANEL = "#f7e5cf"
PANEL_DARK = "#ead0ad"
GREEN = "#2f7d54"
RED = "#b5443d"
MUTED = "#6f655a"


class BuyerReportsApp:
    """Multi-screen desktop wrapper around the existing report runner."""

    def __init__(self, root: tk.Misc, app_root: Path | None = None) -> None:
        self.root = root
        self.project = app_root or project_root()
        self.input_root = self.project / "input"
        self.output_root = self.project / "output"
        self.events: queue.Queue[tuple] = queue.Queue()
        self.worker: threading.Thread | None = None
        self.running = False
        self.customer = ""
        self.mode = ""
        self.checks: tuple[SourceCheck, ...] = ()
        self._background_original = None
        self._background_photo = None

        self.root.title("CTB排程整理器")
        self.root.geometry("1180x760")
        self.root.minsize(980, 650)
        self.root.protocol("WM_DELETE_WINDOW", self._close)
        self.root.configure(bg=PANEL)
        self._setup_styles()
        self._build_background()
        self._show_welcome()
        self.root.after(100, self._poll_events)

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(
            "Buyer.Horizontal.TProgressbar",
            troughcolor="#dfc39d",
            background=NAVY,
            bordercolor="#dfc39d",
            lightcolor=NAVY,
            darkcolor=NAVY,
        )

    def _build_background(self) -> None:
        self.canvas = tk.Canvas(self.root, highlightthickness=0, bd=0, bg=PANEL)
        self.canvas.pack(fill="both", expand=True)
        image_paths = (
            resource_root() / "assets" / "app_background.png",
            self.project / "assets" / "app_background.png",
        )
        image_path = next((path for path in image_paths if path.is_file()), None)
        if Image is not None and image_path is not None:
            self._background_original = Image.open(image_path).convert("RGB")
        self.root.bind("<Configure>", self._resize_background, add="+")
        self._resize_background()
        self.content = tk.Frame(self.root, bg=PANEL, bd=0, highlightthickness=0)
        self._set_content_layout()

    def _set_content_layout(self, *, expanded: bool = False) -> None:
        if expanded:
            self.content.place_configure(
                relx=0.5,
                rely=0.60,
                relwidth=0.94,
                relheight=0.78,
                anchor="center",
            )
        else:
            self.content.place_configure(
                relx=0.5,
                rely=0.635,
                relwidth=0.845,
                relheight=0.615,
                anchor="center",
            )

    def _resize_background(self, _event=None) -> None:
        if self._background_original is None:
            return
        width = max(self.root.winfo_width(), 2)
        height = max(self.root.winfo_height(), 2)
        image = ImageOps.fit(self._background_original, (width, height), method=Image.Resampling.LANCZOS)
        self._background_photo = ImageTk.PhotoImage(image)
        self.canvas.delete("background")
        self.canvas.create_image(0, 0, anchor="nw", image=self._background_photo, tags="background")
        self.canvas.tag_lower("background")

    def _clear_content(self) -> None:
        for child in self.content.winfo_children():
            child.destroy()
        for row in range(10):
            self.content.rowconfigure(row, weight=0, minsize=0)
        self.content.columnconfigure(0, weight=1, minsize=0)
        self._set_content_layout()

    def _header(
        self,
        step: str,
        title: str,
        subtitle: str = "",
        *,
        centered: bool = False,
        compact: bool = False,
    ) -> None:
        self.content.columnconfigure(0, weight=1)
        anchor = "center" if centered else "w"
        sticky = "ew" if centered else "w"
        side_padding = 30 if compact else 36
        if step:
            tk.Label(
                self.content,
                text=step,
                bg=PANEL,
                fg=GOLD,
                font=("Microsoft JhengHei UI", 10 if compact else 12, "bold"),
                anchor=anchor,
                justify="center" if centered else "left",
            ).grid(
                row=0,
                column=0,
                sticky=sticky,
                padx=side_padding,
                pady=(12, 1) if compact else (24, 2),
            )
        tk.Label(
            self.content,
            text=title,
            bg=PANEL,
            fg=NAVY_DARK,
            font=("Microsoft JhengHei UI", 24 if compact else 30, "bold"),
            anchor=anchor,
            justify="center" if centered else "left",
        ).grid(
            row=1,
            column=0,
            sticky=sticky,
            padx=side_padding,
            pady=(12, 0) if compact and not step else (24, 0) if not step else 0,
        )
        if subtitle:
            tk.Label(
                self.content,
                text=subtitle,
                bg=PANEL,
                fg=MUTED,
                font=("Microsoft JhengHei UI", 11 if compact else 13),
                anchor=anchor,
                justify="center" if centered else "left",
                wraplength=900,
            ).grid(
                row=2,
                column=0,
                sticky=sticky,
                padx=side_padding,
                pady=(3, 6) if compact else (5, 14),
            )

    def _show_welcome(self) -> None:
        self._clear_content()
        self._header("", "CTB排程整理器", centered=True)
        body = tk.Frame(self.content, bg=PANEL)
        body.grid(row=3, column=0, sticky="nsew", padx=36, pady=(18, 0))
        self.content.rowconfigure(3, weight=1)
        tk.Label(body, text="請將 Excel 拖入下一步的輸入區，或先放入對應的 input 資料夾。", bg=PANEL, fg=NAVY_DARK, font=("Microsoft JhengHei UI", 16), justify="center").pack(anchor="center", pady=(22, 20))
        tk.Button(body, text="開始使用", command=self._show_customer, width=26, height=2, bg=NAVY, fg="white", activebackground=GOLD, relief="flat", font=("Microsoft JhengHei UI", 14, "bold"), cursor="hand2").pack(anchor="center", pady=(8, 0))

    def _show_customer(self) -> None:
        self._clear_content()
        self._header("STEP 01 / 選擇工廠", "請選擇工廠", "選擇後會依工廠顯示對應的輸入檔檢查規則。")
        body = tk.Frame(self.content, bg=PANEL)
        body.grid(row=3, column=0, sticky="nsew", padx=36, pady=(12, 0))
        self.content.rowconfigure(3, weight=1)
        for col, (label, value, desc) in enumerate((("AVTC", "AVTC", "DPS+PP 報表或 CTB 排程"), ("RAKEN", "RAKEN", "DPS_PP 報表或 Vendor Code CTB 排程"))):
            body.columnconfigure(col, weight=1)
            card = tk.Frame(body, bg=CREAM, highlightthickness=1, highlightbackground="#d4bb98")
            card.grid(row=0, column=col, padx=10, ipadx=30, ipady=20, sticky="n")
            tk.Label(card, text=label, bg=CREAM, fg=NAVY, font=("Microsoft JhengHei UI", 22, "bold")).pack(padx=28, pady=(12, 6))
            tk.Label(card, text=desc, bg=CREAM, fg=MUTED, font=("Microsoft JhengHei UI", 12)).pack(padx=28, pady=(0, 14))
            tk.Button(card, text="選擇", command=lambda selected=value: self._choose_customer(selected), width=18, bg=NAVY, fg="white", activebackground=GOLD, relief="flat", font=("Microsoft JhengHei UI", 13, "bold"), cursor="hand2").pack(pady=(0, 12))

    def _choose_customer(self, customer: str) -> None:
        self.customer = customer
        if customer == "AVTC":
            self._show_avtc_mode()
        else:
            self.mode = ""
            self._show_raken_mode()

    def _show_avtc_mode(self) -> None:
        self._clear_content()
        self._header("STEP 02 / AVTC", "請選擇報表類型", "選擇一種流程後，下一步會檢查輸入檔是否符合預期格式。")
        body = tk.Frame(self.content, bg=PANEL)
        body.grid(row=3, column=0, sticky="nsew", padx=36, pady=(8, 0))
        self.content.rowconfigure(3, weight=1)
        for col, (label, value, desc) in enumerate((("整理DPS+PP", "dps-pp", "輸入 DPS、PP 原始檔，產出三份 DPS / PP 報表。"), ("整理CTB排程", "ctb", "輸入 CTB 排程原檔，產出 CTB.xlsx 與 ETA.xlsx。"))):
            body.columnconfigure(col, weight=1)
            card = tk.Frame(body, bg=CREAM, highlightthickness=1, highlightbackground="#d4bb98")
            card.grid(row=0, column=col, padx=10, ipadx=24, ipady=20, sticky="n")
            tk.Label(card, text=label, bg=CREAM, fg=NAVY, font=("Microsoft JhengHei UI", 20, "bold")).pack(padx=26, pady=(12, 8))
            tk.Label(card, text=desc, bg=CREAM, fg=MUTED, justify="left", wraplength=310, font=("Microsoft JhengHei UI", 12)).pack(padx=26, pady=(0, 16))
            tk.Button(card, text="選擇並檢查輸入", command=lambda selected=value: self._choose_mode(selected), width=22, bg=NAVY, fg="white", activebackground=GOLD, relief="flat", font=("Microsoft JhengHei UI", 12, "bold"), cursor="hand2").pack(pady=(0, 12))

    def _choose_mode(self, mode: str) -> None:
        self.mode = mode
        self._show_input_check()

    def _show_raken_mode(self) -> None:
        self._clear_content()
        self._header("STEP 02 / RAKEN", "請選擇報表類型", "RAKEN 的 DPS_PP 與 CTB 是兩條獨立流程。")
        body = tk.Frame(self.content, bg=PANEL)
        body.grid(row=3, column=0, sticky="nsew", padx=36, pady=(8, 0))
        self.content.rowconfigure(3, weight=1)
        for col, (label, value, desc) in enumerate((
            ("整理DPS_PP", "dps-pp", "輸入 RAKEN DPS、PP 原始檔，產出 DPS、PP、DPS_PP。"),
            ("整理CTB排程", "ctb", "直接讀取 RAKEN CTB，依 Vendor Code 與 OPO 比例產出 CTB/ETA。"),
        )):
            body.columnconfigure(col, weight=1)
            card = tk.Frame(body, bg=CREAM, highlightthickness=1, highlightbackground="#d4bb98")
            card.grid(row=0, column=col, padx=10, ipadx=24, ipady=20, sticky="n")
            tk.Label(card, text=label, bg=CREAM, fg=NAVY, font=("Microsoft JhengHei UI", 20, "bold")).pack(padx=26, pady=(12, 8))
            tk.Label(card, text=desc, bg=CREAM, fg=MUTED, justify="left", wraplength=310, font=("Microsoft JhengHei UI", 12)).pack(padx=26, pady=(0, 16))
            tk.Button(card, text="選擇並檢查輸入", command=lambda selected=value: self._choose_mode(selected), width=22, bg=NAVY, fg="white", activebackground=GOLD, relief="flat", font=("Microsoft JhengHei UI", 12, "bold"), cursor="hand2").pack(pady=(0, 12))

    def _input_folder(self) -> Path:
        if self.customer == "AVTC":
            return self.input_root / "AVTC" / ("CTB" if self.mode == "ctb" else "DPS_PP")
        return self.input_root / "RAKEN" / ("CTB" if self.mode == "ctb" else "DPS_PP")

    def _output_folder(self) -> Path:
        if self.customer == "AVTC":
            return self.output_root / "AVTC" / ("CTB" if self.mode == "ctb" else "DPS_PP")
        return self.output_root / "RAKEN" / ("CTB" if self.mode == "ctb" else "DPS_PP")

    def _show_input_check(self) -> None:
        self._clear_content()
        subtitle = (
            "檢查通過後，下一步設定 Vendor Code 提前天數。"
            if self.customer == "RAKEN" and self.mode == "ctb"
            else "請將excel拖入下方輸入區"
        )
        self._header("STEP 03 / 輸入檢查", "確認輸入檔案", subtitle)
        paths = tk.Frame(self.content, bg=PANEL)
        paths.grid(row=3, column=0, sticky="ew", padx=36)
        paths.columnconfigure(1, weight=1)
        tk.Label(paths, text="輸入資料夾", bg=PANEL, fg=MUTED, font=("Microsoft JhengHei UI", 10, "bold")).grid(row=0, column=0, sticky="w")
        tk.Label(paths, text=str(self._input_folder()), bg=PANEL, fg=NAVY_DARK, font=("Consolas", 10)).grid(row=0, column=1, sticky="w", padx=(12, 0))
        tk.Label(paths, text="輸出資料夾", bg=PANEL, fg=MUTED, font=("Microsoft JhengHei UI", 10, "bold")).grid(row=1, column=0, sticky="w", pady=(4, 0))
        tk.Label(paths, text=str(self._output_folder()), bg=PANEL, fg=NAVY_DARK, font=("Consolas", 10)).grid(row=1, column=1, sticky="w", padx=(12, 0), pady=(4, 0))

        zones = tk.Frame(self.content, bg=PANEL)
        zones.grid(row=4, column=0, sticky="ew", padx=36, pady=(12, 4))
        zones.columnconfigure(0, weight=1)
        zone = tk.Frame(zones, bg=CREAM, height=74, highlightthickness=2, highlightbackground=GOLD)
        zone.grid(row=0, column=0, sticky="ew")
        zone.grid_propagate(False)
        label = tk.Label(zone, text="拖放 Excel 檔案到這裡\n\n也可以按一下選取檔案", bg=CREAM, fg=NAVY, font=("Microsoft JhengHei UI", 11, "bold"), cursor="hand2")
        label.pack(expand=True)
        for target in (zone, label):
            self._register_drop_target(target)
            target.bind("<Button-1>", lambda _event: self._choose_files())

        self.check_frame = tk.Frame(self.content, bg=PANEL)
        self.check_frame.grid(row=5, column=0, sticky="nsew", padx=36, pady=(6, 0))
        self.content.rowconfigure(5, weight=1)
        self._render_checks(())
        actions = tk.Frame(self.content, bg=PANEL)
        actions.grid(row=6, column=0, sticky="ew", padx=36, pady=(10, 20))
        button_bar = tk.Frame(actions, bg=PANEL)
        button_bar.pack(anchor="center")
        tk.Button(button_bar, text="返回上一步", command=self._back, width=14, bg=CREAM, fg=NAVY, relief="flat", font=("Microsoft JhengHei UI", 10, "bold")).pack(side="left")
        self.rescan_button = tk.Button(button_bar, text="重新檢查", command=self._start_source_check, width=14, bg=CREAM, fg=NAVY, relief="flat", font=("Microsoft JhengHei UI", 10, "bold"))
        self.rescan_button.pack(side="left", padx=(8, 0))
        action_label = (
            "設定 Vendor Code 並繼續"
            if self.customer == "RAKEN" and self.mode == "ctb"
            else "確認無誤，開始執行"
        )
        self.start_button = tk.Button(button_bar, text=action_label, command=self._start, width=24, relief="flat", font=("Microsoft JhengHei UI", 10, "bold"))
        self.start_button.pack(side="left", padx=(8, 0))
        self._set_start_button_state(False)
        self._start_source_check()

    def _set_start_button_state(self, enabled: bool) -> None:
        """Apply an obvious enabled/disabled appearance to the run button."""
        if enabled:
            self.start_button.configure(
                state="normal",
                bg=NAVY,
                fg="white",
                activebackground=GOLD,
                activeforeground="white",
                disabledforeground="#777777",
                cursor="hand2",
            )
        else:
            self.start_button.configure(
                state="disabled",
                bg="#c7c7c7",
                fg="#777777",
                activebackground="#c7c7c7",
                activeforeground="#777777",
                disabledforeground="#777777",
                cursor="arrow",
            )

    def _register_drop_target(self, widget: tk.Widget) -> None:
        if DND_FILES is None or not hasattr(widget, "drop_target_register"):
            return
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self._on_drop)
        except tk.TclError:
            pass

    def _choose_files(self) -> None:
        paths = filedialog.askopenfilenames(parent=self.root, title="選擇輸入 Excel", filetypes=(("Excel files", "*.xlsx"), ("All files", "*.*")))
        if paths:
            self._copy_input_files([Path(path) for path in paths])

    def _on_drop(self, event) -> str:
        try:
            paths = [Path(path) for path in self.root.tk.splitlist(event.data)]
        except tk.TclError:
            paths = []
        self._copy_input_files(paths)
        return "break"

    def _copy_input_files(self, paths: Iterable[Path]) -> None:
        destination = self._input_folder()
        destination.mkdir(parents=True, exist_ok=True)
        copied, rejected = [], []
        for source in paths:
            sources = [item for item in source.iterdir() if item.is_file()] if source.is_dir() else [source]
            for item in sources:
                if item.suffix.lower() != ".xlsx" or item.name.startswith("~$"):
                    rejected.append(item.name)
                    continue
                target = destination / item.name
                try:
                    if item.resolve() != target.resolve():
                        shutil.copy2(item, target)
                    copied.append(item.name)
                except OSError as exc:
                    rejected.append(f"{item.name}（{exc}）")
        if copied:
            self._set_check_message(f"已同步 {len(copied)} 個檔案：{', '.join(copied[:3])}{'…' if len(copied) > 3 else ''}", GREEN)
            self._start_source_check()
        if rejected:
            self._set_check_message(f"略過不支援檔案：{', '.join(rejected)}", RED)

    def _set_check_message(self, text: str, color: str) -> None:
        if hasattr(self, "check_message") and self.check_message.winfo_exists():
            self.check_message.configure(text=text, fg=color)

    def _render_checks(self, checks: tuple[SourceCheck, ...]) -> None:
        for child in self.check_frame.winfo_children():
            child.destroy()
        self.check_frame.columnconfigure(1, weight=1)
        if not checks:
            self.check_message = tk.Label(self.check_frame, text="正在檢查輸入檔案…", bg=PANEL, fg=MUTED, font=("Microsoft JhengHei UI", 10))
            self.check_message.grid(row=0, column=0, columnspan=3, sticky="w", pady=4)
            return
        for row, check in enumerate(checks):
            color = GREEN if check.status == "ok" else RED if check.blocks_run else MUTED
            symbol = "✓" if check.status == "ok" else "!" if check.blocks_run else "…"
            tk.Label(self.check_frame, text=symbol, bg=PANEL, fg=color, font=("Arial", 16, "bold"), width=3).grid(row=row, column=0, sticky="w")
            tk.Label(self.check_frame, text=check.label, bg=PANEL, fg=NAVY_DARK, font=("Microsoft JhengHei UI", 10, "bold"), width=18, anchor="w").grid(row=row, column=1, sticky="w")
            tk.Label(self.check_frame, text=check.detail, bg=PANEL, fg=color, font=("Microsoft JhengHei UI", 9), anchor="w", justify="left", wraplength=680).grid(row=row, column=2, sticky="w", pady=3)
        self.check_message = tk.Label(self.check_frame, text="", bg=PANEL, fg=MUTED, font=("Microsoft JhengHei UI", 9), anchor="w")
        self.check_message.grid(row=len(checks), column=0, columnspan=3, sticky="w", pady=(6, 0))

    def _start_source_check(self) -> None:
        if self.running:
            return
        self._render_checks(())
        self._set_start_button_state(False)
        self.rescan_button.configure(state="disabled")

        def worker() -> None:
            try:
                self.events.put(("checks", check_sources(self.customer, self.mode, self.input_root)))
            except Exception as exc:  # noqa: BLE001
                self.events.put(("checks-error", str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _receive_checks(self, checks: tuple[SourceCheck, ...]) -> None:
        self.checks = checks
        self._render_checks(checks)
        self.rescan_button.configure(state="normal")
        can_start = bool(checks) and not any(item.blocks_run for item in checks)
        self._set_start_button_state(can_start)
        self._set_check_message("格式檢查完成，可以開始執行。" if can_start else "格式檢查未通過，請依上方原因修正後重新檢查。", GREEN if can_start else RED)

    def _back(self) -> None:
        self._show_avtc_mode() if self.customer == "AVTC" else self._show_raken_mode()

    def _start(self) -> None:
        if self.running or not self.checks or any(item.blocks_run for item in self.checks):
            return
        if self.customer == "RAKEN" and self.mode == "ctb":
            self._show_raken_ctb_settings()
            return
        self._begin_run()

    def _show_raken_ctb_settings(self) -> None:
        self._clear_content()
        self._header(
            "STEP 04 / RAKEN CTB ETA",
            "設定 Vendor Code 提前天數",
            "可搜尋與排序 Vendor Code，設定預設或個別提前天數後開始排程。",
            compact=True,
        )
        self.content.rowconfigure(3, weight=1)
        settings_host = tk.Frame(self.content, bg=PANEL)
        settings_host.grid(row=3, column=0, sticky="nsew", padx=18, pady=(0, 6))
        settings_host.columnconfigure(0, weight=1)
        settings_host.rowconfigure(0, weight=1)
        if not runner.prepare_raken_ctb_settings_for_gui(
            self.input_root,
            parent=settings_host,
            on_cancel=self._show_input_check,
            on_confirm=lambda _settings: self._begin_run(),
        ):
            messagebox.showerror(
                "Vendor Code 設定錯誤",
                "無法從 RAKEN CTB 載入 Vendor Code，請返回輸入檢查並重新檢查來源檔。",
                parent=self.root,
            )
            self._show_input_check()

    def _begin_run(self) -> None:
        if self.running:
            return
        self.running = True
        self._show_running()
        self.worker = threading.Thread(target=self._run_worker, daemon=True)
        self.worker.start()

    def _show_running(self) -> None:
        self._clear_content()
        mode_label = "整理DPS+PP" if self.mode == "dps-pp" else "整理CTB排程" if self.mode == "ctb" else "RAKEN 報表"
        step = "STEP 05 / 執行中" if self.customer == "RAKEN" and self.mode == "ctb" else "STEP 04 / 執行中"
        self._header(step, f"正在{mode_label}", "請稍候，Excel 整理期間可以從下方查看目前階段與處理紀錄。")
        body = tk.Frame(self.content, bg=PANEL)
        body.grid(row=3, column=0, sticky="nsew", padx=36, pady=(8, 20))
        self.content.rowconfigure(3, weight=1)
        body.columnconfigure(0, weight=1)
        tk.Label(body, text="目前階段", bg=PANEL, fg=MUTED, font=("Microsoft JhengHei UI", 10, "bold")).grid(row=0, column=0, sticky="w")
        self.stage_var = tk.StringVar(value="正在啟動報表產生器…")
        tk.Label(body, textvariable=self.stage_var, bg=PANEL, fg=NAVY_DARK, font=("Microsoft JhengHei UI", 12, "bold")).grid(row=1, column=0, sticky="w", pady=(2, 8))
        self.progress = ttk.Progressbar(body, style="Buyer.Horizontal.TProgressbar", mode="determinate", maximum=1, value=0)
        self.progress.grid(row=2, column=0, sticky="ew", pady=(0, 12))
        self.percent_var = tk.StringVar(value="0%")
        tk.Label(body, textvariable=self.percent_var, bg=PANEL, fg=NAVY, font=("Microsoft JhengHei UI", 10, "bold")).grid(row=3, column=0, sticky="e")
        log_frame = tk.Frame(body, bg=CREAM, highlightthickness=1, highlightbackground="#d4bb98")
        log_frame.grid(row=4, column=0, sticky="nsew", pady=(8, 0))
        body.rowconfigure(4, weight=1)
        self.log_text = tk.Text(log_frame, height=8, wrap="word", state="disabled", bg=CREAM, fg=NAVY_DARK, relief="flat", font=("Consolas", 9))
        self.log_text.pack(side="left", fill="both", expand=True, padx=8, pady=6)
        scroll = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        scroll.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scroll.set)

    def _append_log(self, message: str) -> None:
        if not hasattr(self, "log_text") or not self.log_text.winfo_exists():
            return
        self.log_text.configure(state="normal")
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _run_worker(self) -> None:
        set_runtime_callbacks(log_callback=lambda message: self.events.put(("log", message)), progress_callback=lambda label, current, total: self.events.put(("progress", label, current, total)))
        try:
            argv = ["--customer", self.customer, "--quiet"]
            if self.customer == "AVTC":
                argv.extend(["--avtc-mode", self.mode])
            else:
                argv.extend(["--raken-mode", self.mode])
            self.events.put(("done", runner.main(argv, gui_mode=True)))
        except Exception as exc:  # noqa: BLE001
            self.events.put(("done", 1, str(exc)))
        finally:
            set_runtime_callbacks()

    def _show_finished(self, code: int, error: str = "") -> None:
        self.running = False
        self._clear_content()
        if code == 0:
            step = "STEP 06 / 完成" if self.customer == "RAKEN" and self.mode == "ctb" else "STEP 05 / 完成"
            self._header(step, "報表已完成", "可以開啟輸出資料夾查看本次產出。")
            color, text = GREEN, f"產出位置：{self._output_folder()}"
        else:
            self._header("執行結果", "報表產生失敗", "輸入檔或 Excel 內容可能在執行時出現問題。")
            color, text = RED, error or "請查看 output 資料夾內的 log。"
        body = tk.Frame(self.content, bg=PANEL)
        body.grid(row=3, column=0, sticky="nsew", padx=36, pady=(20, 0))
        tk.Label(body, text=text, bg=PANEL, fg=color, font=("Microsoft JhengHei UI", 11), justify="left", wraplength=850).pack(anchor="w", pady=(0, 18))
        actions = tk.Frame(body, bg=PANEL)
        actions.pack(anchor="center")
        tk.Button(actions, text="開啟 output", command=self._open_output, width=16, bg=NAVY, fg="white", activebackground=GOLD, relief="flat", font=("Microsoft JhengHei UI", 10, "bold")).pack(side="left")
        tk.Button(actions, text="回到首頁", command=self._show_welcome, width=16, bg=CREAM, fg=NAVY, relief="flat", font=("Microsoft JhengHei UI", 10, "bold")).pack(side="left", padx=(8, 0))

    def _poll_events(self) -> None:
        try:
            while True:
                event = self.events.get_nowait()
                if event[0] == "checks":
                    self._receive_checks(event[1])
                elif event[0] == "checks-error":
                    self._receive_checks((SourceCheck("check", "輸入檢查", "error", event[1]),))
                elif event[0] == "log":
                    self._append_log(event[1])
                elif event[0] == "progress":
                    _, label, current, total = event
                    if hasattr(self, "progress") and total:
                        self.progress.configure(maximum=total, value=current)
                        self.percent_var.set(f"{round(current / total * 100)}%")
                    if hasattr(self, "stage_var"):
                        self.stage_var.set(label or "準備中…")
                elif event[0] == "done":
                    self._show_finished(event[1], event[2] if len(event) > 2 else "")
        except queue.Empty:
            pass
        self.root.after(100, self._poll_events)

    def _open_output(self) -> None:
        folder = self._output_folder()
        folder.mkdir(parents=True, exist_ok=True)
        try:
            if sys.platform == "win32":
                os.startfile(str(folder))
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(folder)])
            else:
                subprocess.Popen(["xdg-open", str(folder)])
        except Exception as exc:
            messagebox.showerror("無法開啟資料夾", str(exc), parent=self.root)

    def _close(self) -> None:
        if self.running:
            messagebox.showwarning("報表處理中", "目前仍在產出報表，請等待完成後再關閉。", parent=self.root)
            return
        self.root.destroy()


def _new_root():
    return TkinterDnD.Tk() if TkinterDnD is not None else tk.Tk()


def main() -> int:
    try:
        root = _new_root()
    except tk.TclError as exc:
        print(f"無法啟動圖形介面，改用終端機模式：{exc}", file=sys.stderr)
        return runner.main([])
    BuyerReportsApp(root)
    root.mainloop()
    return 0
