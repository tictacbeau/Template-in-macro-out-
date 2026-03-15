"""
Main application window: payer sidebar (left) + config panel (right) + log panel (bottom).
Manages the file watcher, processing pipeline, and GUI update loop.
"""

import os
import queue
import threading
import tkinter as tk
from tkinter import ttk, messagebox
from typing import List, Optional

import app.config as cfg
from app.models import PayerConfig, LogEntry
from app.core.watcher import WatcherManager, PollingWatcher, WATCHDOG_AVAILABLE, InboxEvent
from app.core.processor import ProcessingPipeline
from app.gui.payer_panel import PayerPanel
from app.gui.log_panel import LogPanel


class AppWindow:
    """Root application window."""

    def __init__(self, root: tk.Tk):
        self._root = root
        self._payers: List[PayerConfig] = []
        self._selected_payer: Optional[str] = None

        # Inter-thread communication queues
        self._log_queue: queue.Queue = queue.Queue()
        self._inbox_queue: queue.Queue = queue.Queue()

        # Watcher + pipeline (started after UI is ready)
        self._watcher_mgr = WatcherManager(self._inbox_queue)
        self._pipeline = ProcessingPipeline(self._log_queue, lambda: list(self._payers))

        self._build_ui()
        self._load_config()
        self._start_background()

        # Poll the log queue every 150 ms
        self._root.after(150, self._poll_queues)

    # ------------------------------------------------------------------ #
    # UI construction
    # ------------------------------------------------------------------ #

    def _build_ui(self):
        self._root.title(f"{cfg.APP_TITLE}  v{cfg.APP_VERSION}")
        self._root.geometry("1280x780")
        self._root.minsize(900, 600)

        # Apply a modern ttk style
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background="#f0f2f5")
        style.configure("Card.TFrame", background="#ffffff", relief="flat")
        style.configure("Sidebar.TFrame", background="#2c3e50")
        style.configure("TLabel", background="#f0f2f5")
        style.configure("Accent.TButton", foreground="white", background="#3498db")

        # ---- Top header bar ----
        header = tk.Frame(self._root, bg="#2c3e50", height=48)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(header, text=f"  {cfg.APP_TITLE}", bg="#2c3e50", fg="white",
                 font=("Segoe UI", 14, "bold")).pack(side="left", pady=8)
        tk.Label(header, text=f"v{cfg.APP_VERSION}  |  Portable Excel Automation",
                 bg="#2c3e50", fg="#7f8c8d", font=("Segoe UI", 9)).pack(side="left", padx=8, pady=8)

        # Watcher status indicator
        self._watch_status_var = tk.StringVar(value="")
        tk.Label(header, textvariable=self._watch_status_var,
                 bg="#2c3e50", fg="#27ae60", font=("Segoe UI", 9)).pack(side="right", padx=16)

        # ---- Main paned window (horizontal split) ----
        main_pane = tk.PanedWindow(self._root, orient="horizontal",
                                   sashwidth=4, bg="#ddd")
        main_pane.pack(fill="both", expand=True)

        # ---- Left sidebar: payer list ----
        sidebar = tk.Frame(main_pane, bg="#2c3e50", width=210)
        sidebar.pack_propagate(False)
        main_pane.add(sidebar, minsize=180)

        tk.Label(sidebar, text="PAYERS", bg="#2c3e50", fg="#7f8c8d",
                 font=("Segoe UI", 8, "bold")).pack(padx=10, pady=(12, 4), anchor="w")

        # Payer listbox
        list_frame = tk.Frame(sidebar, bg="#2c3e50")
        list_frame.pack(fill="both", expand=True)

        self._payer_listbox = tk.Listbox(
            list_frame,
            bg="#2c3e50", fg="#ecf0f1",
            selectbackground="#3498db", selectforeground="white",
            font=("Segoe UI", 10),
            bd=0, highlightthickness=0, activestyle="none",
            relief="flat",
        )
        self._payer_listbox.pack(fill="both", expand=True)
        self._payer_listbox.bind("<<ListboxSelect>>", self._on_payer_selected)

        # Add payer button
        add_btn = tk.Button(
            sidebar, text="+ Add Payer",
            bg="#27ae60", fg="white", relief="flat",
            font=("Segoe UI", 9, "bold"), pady=6,
            command=self._add_payer,
        )
        add_btn.pack(fill="x", padx=8, pady=8)

        # ---- Right side: vertical pane (config top, log bottom) ----
        right_pane = tk.PanedWindow(main_pane, orient="vertical",
                                    sashwidth=4, bg="#ddd")
        main_pane.add(right_pane, minsize=500)

        # Config panel (top right)
        self._payer_panel = PayerPanel(
            right_pane,
            on_save=self._on_payer_save,
            on_delete=self._on_payer_delete,
        )
        right_pane.add(self._payer_panel, minsize=300)

        # Log panel (bottom right)
        self._log_panel = LogPanel(
            right_pane,
            on_pause_payer=self._handle_payer_pause,
        )
        right_pane.add(self._log_panel, minsize=140)

        # Keyboard shortcut: Ctrl+S saves current payer
        self._root.bind("<Control-s>", lambda e: self._payer_panel._save())

        # On close: stop watchers + pipeline
        self._root.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------ #
    # Config load / save
    # ------------------------------------------------------------------ #

    def _load_config(self):
        self._payers = cfg.load_payers()
        self._refresh_payer_list()

    def _save_config(self):
        cfg.save_payers(self._payers)

    # ------------------------------------------------------------------ #
    # Payer list management
    # ------------------------------------------------------------------ #

    def _refresh_payer_list(self):
        self._payer_listbox.delete(0, "end")
        for p in self._payers:
            status = "●" if p.is_configured() else "○"
            if p.queue_paused:
                status = "⚠"
            color = "#27ae60" if p.is_configured() else "#e74c3c" if p.queue_paused else "#f39c12"
            self._payer_listbox.insert("end", f"  {status} {p.name}")
            idx = self._payer_listbox.size() - 1
            self._payer_listbox.itemconfig(idx, fg=color)

    def _on_payer_selected(self, _event=None):
        sel = self._payer_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        if idx >= len(self._payers):
            return
        payer = self._payers[idx]
        self._selected_payer = payer.name
        self._payer_panel.load_payer(payer)

    def _add_payer(self):
        new = PayerConfig(name=f"New Payer {len(self._payers)+1}")
        self._payers.append(new)
        self._save_config()
        self._refresh_payer_list()
        self._payer_listbox.selection_clear(0, "end")
        self._payer_listbox.selection_set(len(self._payers) - 1)
        self._on_payer_selected()

    def _on_payer_save(self, updated_payer: PayerConfig):
        idx = next((i for i, p in enumerate(self._payers) if p.name == self._selected_payer), None)
        if idx is not None:
            self._payers[idx] = updated_payer
        else:
            self._payers.append(updated_payer)
        self._selected_payer = updated_payer.name
        self._save_config()
        self._refresh_payer_list()
        self._restart_watcher_for(updated_payer)

    def _on_payer_delete(self, payer_name: str):
        self._watcher_mgr.stop_watching(payer_name)
        self._payers = [p for p in self._payers if p.name != payer_name]
        self._save_config()
        self._payer_panel.clear()
        self._selected_payer = None
        self._refresh_payer_list()

    # ------------------------------------------------------------------ #
    # Error / pause handling
    # ------------------------------------------------------------------ #

    def _handle_payer_pause(self, payer_name: str, resume: bool = False):
        for p in self._payers:
            if p.name == payer_name:
                p.queue_paused = not resume
                break
        self._save_config()
        self._refresh_payer_list()
        if resume:
            self._pipeline.resume_payer(payer_name)
            self._log_gui(LogEntry(
                timestamp=__import__("datetime").datetime.now(),
                payer_name=payer_name,
                message="Queue resumed by user.",
                level="info",
            ))

    # ------------------------------------------------------------------ #
    # Background workers
    # ------------------------------------------------------------------ #

    def _start_background(self):
        # Start file watchers for all configured payers
        for p in self._payers:
            if p.inbox_folder and p.enabled:
                self._restart_watcher_for(p)

        # Start processing pipeline worker
        self._pipeline.start()

        # Pump inbox events from watcher → pipeline
        threading.Thread(target=self._inbox_pump, daemon=True).start()

        self._update_watch_status()

    def _inbox_pump(self):
        """Forward InboxEvent objects from watcher queue to pipeline."""
        while True:
            try:
                event = self._inbox_queue.get(timeout=1.0)
                self._pipeline.enqueue_file(event)
            except queue.Empty:
                continue

    def _restart_watcher_for(self, payer: PayerConfig):
        self._watcher_mgr.stop_watching(payer.name)
        if payer.inbox_folder and payer.enabled:
            if WATCHDOG_AVAILABLE:
                ok = self._watcher_mgr.start_watching(payer.name, payer.inbox_folder)
            else:
                # Fallback polling watcher
                pw = PollingWatcher(payer.name, payer.inbox_folder, self._inbox_queue)
                pw.start()
                ok = True
            if ok:
                self._log_gui(LogEntry(
                    timestamp=__import__("datetime").datetime.now(),
                    payer_name=payer.name,
                    message=f"Now watching: {payer.inbox_folder}",
                    level="info",
                ))
        self._update_watch_status()

    def _update_watch_status(self):
        active = sum(1 for p in self._payers if self._watcher_mgr.is_watching(p.name))
        self._watch_status_var.set(f"● {active} folder{'s' if active != 1 else ''} watching")

    # ------------------------------------------------------------------ #
    # Queue polling (GUI thread)
    # ------------------------------------------------------------------ #

    def _poll_queues(self):
        try:
            while True:
                item = self._log_queue.get_nowait()
                if isinstance(item, LogEntry):
                    self._log_gui(item)
                    if item.needs_review:
                        self._handle_payer_pause(item.payer_name, resume=False)
                elif isinstance(item, tuple) and item[0] == "pause_payer":
                    self._handle_payer_pause(item[1], resume=False)
        except queue.Empty:
            pass
        finally:
            self._root.after(150, self._poll_queues)

    def _log_gui(self, entry: LogEntry):
        """Add a log entry to the log panel (must be called from the GUI thread)."""
        self._log_panel.add_entry(entry)
        self._update_watch_status()

    # ------------------------------------------------------------------ #
    # Close
    # ------------------------------------------------------------------ #

    def _on_close(self):
        self._watcher_mgr.stop_all()
        self._pipeline.stop()
        self._root.destroy()
