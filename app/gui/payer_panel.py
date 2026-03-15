"""
Payer configuration panel: right-side panel shown when a payer is selected.
Handles inbox folder, template upload, column mapping, and per-payer controls.
"""

import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import Callable, Optional

from app.models import PayerConfig
from app.core.file_reader import get_headers
from app.core.template_analyzer import analyze_template
from app.core.column_mapper import auto_map_columns


class PayerPanel(ttk.Frame):
    """
    Displays and edits the configuration for a single payer.
    Calls on_save(payer) when the user saves changes.
    """

    def __init__(
        self,
        parent,
        on_save: Callable[[PayerConfig], None],
        on_delete: Callable[[str], None],
        **kwargs,
    ):
        super().__init__(parent, **kwargs)
        self._on_save = on_save
        self._on_delete = on_delete
        self._payer: Optional[PayerConfig] = None
        self._build_ui()

    # ------------------------------------------------------------------ #
    # Load / clear
    # ------------------------------------------------------------------ #

    def load_payer(self, payer: PayerConfig):
        self._payer = payer
        self._name_var.set(payer.name)
        self._inbox_var.set(payer.inbox_folder)
        self._source_var.set(payer.source_sample_path)
        self._template_var.set(payer.template_path)
        self._enabled_var.set(payer.enabled)
        self._update_status()
        self._update_mapping_summary()

    def clear(self):
        self._payer = None
        self._name_var.set("")
        self._inbox_var.set("")
        self._source_var.set("")
        self._template_var.set("")
        self._enabled_var.set(True)
        self._status_var.set("")
        self._mapping_summary.set("No mappings configured.")

    # ------------------------------------------------------------------ #
    # UI construction
    # ------------------------------------------------------------------ #

    def _build_ui(self):
        self._name_var = tk.StringVar()
        self._inbox_var = tk.StringVar()
        self._source_var = tk.StringVar()
        self._template_var = tk.StringVar()
        self._enabled_var = tk.BooleanVar(value=True)
        self._status_var = tk.StringVar()
        self._mapping_summary = tk.StringVar(value="No mappings configured.")

        # Scrollable canvas for the whole panel
        canvas = tk.Canvas(self, highlightthickness=0, bg="#f0f2f5")
        sb = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        inner = tk.Frame(canvas, bg="#f0f2f5")
        frame_id = canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(frame_id, width=e.width))

        pad = {"padx": 16, "pady": 6}

        # ---- Payer name ----
        self._section(inner, "Payer")
        name_frame = ttk.Frame(inner)
        name_frame.pack(fill="x", **pad)
        ttk.Label(name_frame, text="Name:", width=14, anchor="e").pack(side="left")
        ttk.Entry(name_frame, textvariable=self._name_var, width=32).pack(side="left", padx=6)
        ttk.Checkbutton(name_frame, text="Enabled", variable=self._enabled_var).pack(side="left", padx=10)

        # ---- Inbox folder ----
        self._section(inner, "Inbox Folder")
        inbox_frame = ttk.Frame(inner)
        inbox_frame.pack(fill="x", **pad)
        ttk.Label(inbox_frame, text="Folder:", width=14, anchor="e").pack(side="left")
        ttk.Entry(inbox_frame, textvariable=self._inbox_var, width=40).pack(side="left", padx=6)
        ttk.Button(inbox_frame, text="Browse…", command=self._browse_inbox).pack(side="left")

        status_frame = ttk.Frame(inner)
        status_frame.pack(fill="x", padx=16, pady=(0, 4))
        ttk.Label(status_frame, text="", width=14).pack(side="left")
        self._status_lbl = ttk.Label(status_frame, textvariable=self._status_var,
                                     font=("Segoe UI", 9), foreground="#27ae60")
        self._status_lbl.pack(side="left", padx=6)

        # ---- Templates ----
        self._section(inner, "Templates")

        # Source sample
        src_frame = ttk.Frame(inner)
        src_frame.pack(fill="x", **pad)
        ttk.Label(src_frame, text="Source sample:", width=14, anchor="e").pack(side="left")
        ttk.Entry(src_frame, textvariable=self._source_var, width=40).pack(side="left", padx=6)
        ttk.Button(src_frame, text="Browse…", command=self._browse_source).pack(side="left")
        ttk.Label(src_frame, text="(raw data file — used to detect column names)",
                  foreground="#888", font=("Segoe UI", 8)).pack(side="left", padx=8)

        # Target template
        tpl_frame = ttk.Frame(inner)
        tpl_frame.pack(fill="x", **pad)
        ttk.Label(tpl_frame, text="Target template:", width=14, anchor="e").pack(side="left")
        ttk.Entry(tpl_frame, textvariable=self._template_var, width=40).pack(side="left", padx=6)
        ttk.Button(tpl_frame, text="Browse…", command=self._browse_template).pack(side="left")
        ttk.Label(tpl_frame, text="(formatted .xlsx showing exactly what output should look like)",
                  foreground="#888", font=("Segoe UI", 8)).pack(side="left", padx=8)

        # Analyze button
        analyze_frame = ttk.Frame(inner)
        analyze_frame.pack(fill="x", padx=16, pady=(2, 8))
        ttk.Label(analyze_frame, text="", width=14).pack(side="left")
        ttk.Button(
            analyze_frame, text="⚙  Analyze Templates & Map Columns",
            command=self._analyze_and_map,
        ).pack(side="left", padx=6)

        # ---- Column mappings ----
        self._section(inner, "Column Mappings")
        map_frame = ttk.Frame(inner)
        map_frame.pack(fill="x", **pad)
        ttk.Label(map_frame, text="", width=14).pack(side="left")
        map_inner = ttk.Frame(map_frame)
        map_inner.pack(side="left", fill="x", expand=True)
        ttk.Label(map_inner, textvariable=self._mapping_summary,
                  foreground="#555", wraplength=480).pack(anchor="w")
        ttk.Button(map_inner, text="Edit Mappings…", command=self._edit_mappings).pack(anchor="w", pady=4)

        # ---- Action buttons ----
        btn_row = ttk.Frame(inner)
        btn_row.pack(fill="x", padx=16, pady=16)
        ttk.Button(btn_row, text="Save Payer Config", command=self._save,
                   style="Accent.TButton").pack(side="left", padx=4)
        ttk.Button(btn_row, text="Delete Payer",
                   command=self._delete).pack(side="right", padx=4)

        # Placeholder when no payer selected
        self._no_payer_lbl = ttk.Label(
            self, text="Select or add a payer on the left.",
            foreground="#aaa", font=("Segoe UI", 12),
        )

    # ------------------------------------------------------------------ #
    # Browse helpers
    # ------------------------------------------------------------------ #

    def _browse_inbox(self):
        folder = filedialog.askdirectory(title="Select Inbox Folder",
                                         initialdir=self._inbox_var.get() or ".")
        if folder:
            self._inbox_var.set(folder)

    def _browse_source(self):
        path = filedialog.askopenfilename(
            title="Select Source Sample File",
            filetypes=[("Excel/CSV", "*.xlsx *.xls *.csv"), ("All files", "*.*")],
            initialdir=os.path.dirname(self._source_var.get()) or ".",
        )
        if path:
            self._source_var.set(path)

    def _browse_template(self):
        path = filedialog.askopenfilename(
            title="Select Target Template File (formatted .xlsx)",
            filetypes=[("Excel", "*.xlsx"), ("All files", "*.*")],
            initialdir=os.path.dirname(self._template_var.get()) or ".",
        )
        if path:
            self._template_var.set(path)

    # ------------------------------------------------------------------ #
    # Analysis
    # ------------------------------------------------------------------ #

    def _analyze_and_map(self):
        source_path = self._source_var.get().strip()
        template_path = self._template_var.get().strip()

        if not source_path or not os.path.exists(source_path):
            messagebox.showerror("Missing File", "Please select a valid source sample file first.")
            return
        if not template_path or not os.path.exists(template_path):
            messagebox.showerror("Missing File", "Please select a valid target template file first.")
            return

        try:
            self.config(cursor="watch")
            self.update()

            # Read source headers
            source_headers = get_headers(source_path)

            # Analyze template structure + formatting
            template_config = analyze_template(template_path)
            template_headers = [c.header for c in template_config.columns]

            if not source_headers:
                raise ValueError("Could not read any column headers from the source file.")
            if not template_headers:
                raise ValueError("Could not find any column headers in the template file.")

            # Auto-map
            from app.core.file_reader import read_file
            _, src_rows = read_file(source_path)
            mappings = auto_map_columns(source_headers, template_headers, source_sample_rows=src_rows)

            # Open mapping dialog for confirmation
            from app.gui.mapping_dialog import ColumnMappingDialog
            dlg = ColumnMappingDialog(
                self.winfo_toplevel(),
                source_headers,
                template_headers,
                mappings,
            )
            confirmed = dlg.show()

            if confirmed is not None:
                if self._payer is None:
                    self._payer = PayerConfig(name=self._name_var.get() or "New Payer")
                self._payer.template_config = template_config
                self._payer.column_mappings = confirmed
                self._payer.source_sample_path = source_path
                self._payer.template_path = template_path
                self._update_mapping_summary()
                messagebox.showinfo(
                    "Analysis Complete",
                    f"Template analyzed: {len(template_headers)} columns found.\n"
                    f"{len(confirmed)} column mappings configured.",
                )

        except Exception as exc:
            messagebox.showerror("Analysis Error", str(exc))
        finally:
            self.config(cursor="")

    def _edit_mappings(self):
        if not self._payer or not self._payer.template_config:
            messagebox.showwarning("Not Ready",
                                   "Please analyze the templates first to load column information.")
            return

        source_path = self._source_var.get().strip()
        source_headers = []
        if source_path and os.path.exists(source_path):
            try:
                source_headers = get_headers(source_path)
            except Exception:
                pass

        template_headers = [c.header for c in self._payer.template_config.columns]

        from app.gui.mapping_dialog import ColumnMappingDialog
        dlg = ColumnMappingDialog(
            self.winfo_toplevel(),
            source_headers,
            template_headers,
            self._payer.column_mappings,
        )
        confirmed = dlg.show()
        if confirmed is not None:
            self._payer.column_mappings = confirmed
            self._update_mapping_summary()

    # ------------------------------------------------------------------ #
    # Save / delete
    # ------------------------------------------------------------------ #

    def _save(self):
        name = self._name_var.get().strip()
        if not name:
            messagebox.showerror("Validation", "Payer name cannot be empty.")
            return

        if self._payer is None:
            self._payer = PayerConfig(name=name)

        self._payer.name = name
        self._payer.inbox_folder = self._inbox_var.get().strip()
        self._payer.source_sample_path = self._source_var.get().strip()
        self._payer.template_path = self._template_var.get().strip()
        self._payer.enabled = self._enabled_var.get()

        self._on_save(self._payer)
        messagebox.showinfo("Saved", f"Payer '{name}' configuration saved.")

    def _delete(self):
        if not self._payer:
            return
        if messagebox.askyesno("Delete Payer",
                               f"Delete payer '{self._payer.name}'?\nThis cannot be undone."):
            self._on_delete(self._payer.name)

    # ------------------------------------------------------------------ #
    # Helpers
    # ------------------------------------------------------------------ #

    def _section(self, parent, title: str):
        f = ttk.Frame(parent)
        f.pack(fill="x", padx=16, pady=(12, 2))
        ttk.Label(f, text=title, font=("Segoe UI", 10, "bold"),
                  foreground="#2c3e50").pack(side="left")
        ttk.Separator(f, orient="horizontal").pack(side="left", fill="x", expand=True, padx=8)

    def _update_status(self):
        if not self._payer:
            self._status_var.set("")
            return
        folder = self._payer.inbox_folder
        if not folder:
            self._status_var.set("○ No inbox folder set")
            self._status_lbl.configure(foreground="#e74c3c")
        elif self._payer.is_configured():
            self._status_var.set("● Watching (fully configured)")
            self._status_lbl.configure(foreground="#27ae60")
        else:
            self._status_var.set("⚠ Partially configured — template/mappings needed")
            self._status_lbl.configure(foreground="#f39c12")

    def _update_mapping_summary(self):
        if not self._payer or not self._payer.column_mappings:
            self._mapping_summary.set("No mappings configured.")
            return
        lines = []
        for m in self._payer.column_mappings[:8]:
            src = m.source_col or "(none)"
            lines.append(f"  {src}  →  {m.target_col}  [{m.transform}]")
        if len(self._payer.column_mappings) > 8:
            lines.append(f"  … and {len(self._payer.column_mappings) - 8} more")
        self._mapping_summary.set("\n".join(lines))
