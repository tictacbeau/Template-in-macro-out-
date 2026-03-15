"""
Log panel: scrollable activity log at the bottom of the main window.
Displays color-coded entries; error entries show a "Review" button.
"""

import tkinter as tk
from tkinter import ttk, messagebox
import os
from datetime import datetime
from typing import Callable, Optional

from app.models import LogEntry

# Color scheme
COLORS = {
    "info":    {"bg": "#f8f9fa", "fg": "#2c3e50", "tag": "info"},
    "success": {"bg": "#d4edda", "fg": "#155724", "tag": "success"},
    "warning": {"bg": "#fff3cd", "fg": "#856404", "tag": "warning"},
    "error":   {"bg": "#f8d7da", "fg": "#721c24", "tag": "error"},
}


class LogPanel(ttk.Frame):
    """
    Scrollable log panel.
    Each entry shows: timestamp | payer | level icon | message
    Error entries with needs_review=True show a [Review] and [Skip] button.
    """

    def __init__(self, parent, on_pause_payer: Optional[Callable] = None, **kwargs):
        super().__init__(parent, **kwargs)
        self._on_pause_payer = on_pause_payer
        self._entries: list = []
        self._build_ui()

    def _build_ui(self):
        # Title bar
        title_bar = ttk.Frame(self, style="Card.TFrame")
        title_bar.pack(fill="x", padx=0, pady=0)

        ttk.Label(title_bar, text="  Activity Log", font=("Segoe UI", 10, "bold"),
                  foreground="#2c3e50").pack(side="left", pady=4)

        btn_frame = ttk.Frame(title_bar)
        btn_frame.pack(side="right", padx=6)
        ttk.Button(btn_frame, text="Clear", width=6,
                   command=self.clear).pack(side="left", padx=2)
        ttk.Button(btn_frame, text="Export…", width=8,
                   command=self._export).pack(side="left", padx=2)

        # Canvas + scrollbar for the log entries
        container = ttk.Frame(self)
        container.pack(fill="both", expand=True)

        self._canvas = tk.Canvas(container, bg="#f8f9fa", highlightthickness=0)
        sb = ttk.Scrollbar(container, orient="vertical", command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=sb.set)

        sb.pack(side="right", fill="y")
        self._canvas.pack(side="left", fill="both", expand=True)

        self._inner = ttk.Frame(self._canvas)
        self._inner_id = self._canvas.create_window((0, 0), window=self._inner, anchor="nw")

        self._inner.bind("<Configure>", self._on_inner_configure)
        self._canvas.bind("<Configure>", self._on_canvas_configure)
        self._canvas.bind("<MouseWheel>", self._on_mousewheel)

    def _on_inner_configure(self, _):
        self._canvas.configure(scrollregion=self._canvas.bbox("all"))

    def _on_canvas_configure(self, event):
        self._canvas.itemconfigure(self._inner_id, width=event.width)

    def _on_mousewheel(self, event):
        self._canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    # ------------------------------------------------------------------ #
    # Public
    # ------------------------------------------------------------------ #

    def add_entry(self, entry: LogEntry):
        """Add a LogEntry to the log. Thread-safe via tk.after from caller."""
        self._entries.append(entry)
        self._render_entry(entry)
        # Auto-scroll to bottom
        self._canvas.update_idletasks()
        self._canvas.yview_moveto(1.0)

    def clear(self):
        for widget in self._inner.winfo_children():
            widget.destroy()
        self._entries.clear()

    # ------------------------------------------------------------------ #
    # Rendering
    # ------------------------------------------------------------------ #

    def _render_entry(self, entry: LogEntry):
        colors = COLORS.get(entry.level, COLORS["info"])
        row_frame = tk.Frame(self._inner, bg=colors["bg"],
                             bd=0, relief="flat", pady=2)
        row_frame.pack(fill="x", padx=4, pady=1)

        icon = {"info": "ℹ", "success": "✓", "warning": "⚠", "error": "✗"}.get(entry.level, "·")
        ts = entry.timestamp.strftime("%H:%M:%S")

        label_text = f"  {ts}  {icon}  [{entry.payer_name}]  {entry.message}"
        lbl = tk.Label(
            row_frame, text=label_text, anchor="w",
            bg=colors["bg"], fg=colors["fg"],
            font=("Consolas", 9), wraplength=800, justify="left",
        )
        lbl.pack(side="left", fill="x", expand=True)

        if entry.needs_review:
            btn_frame = tk.Frame(row_frame, bg=colors["bg"])
            btn_frame.pack(side="right", padx=4)

            rev_btn = tk.Button(
                btn_frame, text="Review",
                bg="#e74c3c", fg="white", relief="flat",
                font=("Segoe UI", 8, "bold"), padx=6,
                command=lambda e=entry: self._show_review_dialog(e),
            )
            rev_btn.pack(side="left", padx=2)

            skip_btn = tk.Button(
                btn_frame, text="Dismiss",
                bg="#95a5a6", fg="white", relief="flat",
                font=("Segoe UI", 8), padx=6,
                command=row_frame.destroy,
            )
            skip_btn.pack(side="left", padx=2)

    def _show_review_dialog(self, entry: LogEntry):
        dlg = tk.Toplevel(self.winfo_toplevel())
        dlg.title("Error Review")
        dlg.geometry("600x400")
        dlg.resizable(True, True)
        dlg.grab_set()

        ttk.Label(dlg, text="Error Details", font=("Segoe UI", 13, "bold"),
                  foreground="#e74c3c").pack(padx=16, pady=(16, 4), anchor="w")

        info_frame = ttk.LabelFrame(dlg, text="Details", padding=8)
        info_frame.pack(fill="x", padx=16, pady=4)

        for label, value in [
            ("Payer:", entry.payer_name),
            ("Time:", entry.timestamp.strftime("%Y-%m-%d %H:%M:%S")),
            ("File:", entry.source_file or "(unknown)"),
            ("Error:", entry.message),
        ]:
            row = ttk.Frame(info_frame)
            row.pack(fill="x", pady=2)
            ttk.Label(row, text=label, width=8, anchor="e",
                      font=("Segoe UI", 9, "bold")).pack(side="left")
            ttk.Label(row, text=value, wraplength=480, anchor="w",
                      foreground="#2c3e50").pack(side="left", padx=4)

        note = ttk.Label(
            dlg,
            text=(
                "The problem file has been moved to the payer's 'errors' subfolder.\n"
                "Fix the issue (update column mappings if needed), then click 'Resume Queue'."
            ),
            wraplength=560, foreground="#555",
        )
        note.pack(padx=16, pady=8)

        btn_row = ttk.Frame(dlg)
        btn_row.pack(fill="x", padx=16, pady=(4, 16))

        def open_errors_folder():
            folder = os.path.dirname(entry.source_file)
            if os.path.isdir(folder):
                import subprocess, sys
                if sys.platform == "win32":
                    os.startfile(folder)
                else:
                    subprocess.Popen(["xdg-open", folder])

        ttk.Button(btn_row, text="Open Error Folder",
                   command=open_errors_folder).pack(side="left", padx=4)

        def copy_to_clipboard():
            dlg.clipboard_clear()
            dlg.clipboard_append(
                f"Payer: {entry.payer_name}\n"
                f"Time: {entry.timestamp}\n"
                f"File: {entry.source_file}\n"
                f"Error: {entry.message}"
            )
            messagebox.showinfo("Copied", "Error details copied to clipboard.", parent=dlg)

        ttk.Button(btn_row, text="Copy Details",
                   command=copy_to_clipboard).pack(side="left", padx=4)

        if self._on_pause_payer:
            def resume():
                self._on_pause_payer(entry.payer_name, resume=True)
                dlg.destroy()

            ttk.Button(btn_row, text="Resume Queue",
                       command=resume).pack(side="right", padx=4)

        ttk.Button(btn_row, text="Close", command=dlg.destroy).pack(side="right", padx=4)

    def _export(self):
        from tkinter import filedialog
        path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text file", "*.txt"), ("All files", "*.*")],
            title="Export Log",
        )
        if not path:
            return
        lines = []
        for e in self._entries:
            lines.append(
                f"{e.timestamp.strftime('%Y-%m-%d %H:%M:%S')} [{e.level.upper():7}]"
                f" [{e.payer_name}] {e.message}"
            )
            if e.source_file:
                lines.append(f"    File: {e.source_file}")
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
        messagebox.showinfo("Exported", f"Log saved to:\n{path}")
