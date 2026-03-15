"""
Column mapping dialog: lets the user review and correct auto-suggested column mappings.
Shows a table of (source column → target column, transform type) rows with dropdowns.
"""

import tkinter as tk
from tkinter import ttk, messagebox
from typing import List, Optional

from app.models import ColumnMapping, TRANSFORM_TYPES, TRANSFORM_LABELS


class ColumnMappingDialog:
    """
    Modal dialog for reviewing/editing column mappings.
    Returns the updated list of ColumnMapping objects, or None if cancelled.
    """

    def __init__(
        self,
        parent: tk.Widget,
        source_headers: List[str],
        template_headers: List[str],
        current_mappings: List[ColumnMapping],
    ):
        self._source_headers = ["(none)"] + source_headers
        self._template_headers = template_headers
        self._current_mappings = current_mappings
        self._result: Optional[List[ColumnMapping]] = None

        self._dlg = tk.Toplevel(parent)
        self._dlg.title("Column Mapping")
        self._dlg.geometry("760x500")
        self._dlg.resizable(True, True)
        self._dlg.grab_set()

        self._rows: List[dict] = []  # each dict: {src_var, tgt_var, xfm_var}
        self._build_ui()
        self._populate()

    def show(self) -> Optional[List[ColumnMapping]]:
        self._dlg.wait_window()
        return self._result

    # ------------------------------------------------------------------ #
    # UI construction
    # ------------------------------------------------------------------ #

    def _build_ui(self):
        # Header
        header = tk.Frame(self._dlg, bg="#2c3e50", pady=8)
        header.pack(fill="x")
        tk.Label(header, text="  Column Mapping", bg="#2c3e50", fg="white",
                 font=("Segoe UI", 12, "bold")).pack(side="left")
        tk.Label(
            header,
            text="Map each template column to a source column and choose how to format it.",
            bg="#2c3e50", fg="#bdc3c7", font=("Segoe UI", 9),
        ).pack(side="left", padx=16)

        # Table area (scrollable)
        table_outer = ttk.Frame(self._dlg)
        table_outer.pack(fill="both", expand=True, padx=8, pady=6)

        canvas = tk.Canvas(table_outer, highlightthickness=0)
        sb = ttk.Scrollbar(table_outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        self._table_frame = ttk.Frame(canvas)
        self._frame_id = canvas.create_window((0, 0), window=self._table_frame, anchor="nw")
        self._table_frame.bind("<Configure>", lambda e: canvas.configure(
            scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(self._frame_id, width=e.width))
        canvas.bind("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        # Column headers
        for col_idx, (label, width) in enumerate([
            ("Template Column", 22),
            ("", 3),
            ("Source Column", 22),
            ("Transform / Format", 18),
            ("", 4),
        ]):
            ttk.Label(self._table_frame, text=label, font=("Segoe UI", 9, "bold"),
                      foreground="#555").grid(row=0, column=col_idx, padx=4, pady=(4, 2), sticky="w")

        ttk.Separator(self._table_frame, orient="horizontal").grid(
            row=1, columnspan=5, sticky="ew", padx=2)

        # Bottom buttons
        btn_row = ttk.Frame(self._dlg)
        btn_row.pack(fill="x", padx=8, pady=8)

        ttk.Button(btn_row, text="Add Row", command=self._add_row).pack(side="left", padx=4)
        ttk.Button(btn_row, text="Auto-suggest All",
                   command=self._auto_suggest).pack(side="left", padx=4)

        ttk.Button(btn_row, text="Cancel",
                   command=self._dlg.destroy).pack(side="right", padx=4)
        ttk.Button(btn_row, text="Save Mappings",
                   command=self._save).pack(side="right", padx=4)

    def _populate(self):
        """Fill the table with current mappings."""
        for widget in self._table_frame.winfo_children():
            if int(widget.grid_info().get("row", 0)) >= 2:
                widget.destroy()
        self._rows.clear()

        for mapping in self._current_mappings:
            self._add_row(mapping)

    # ------------------------------------------------------------------ #
    # Row management
    # ------------------------------------------------------------------ #

    def _add_row(self, mapping: Optional[ColumnMapping] = None):
        row_idx = len(self._rows) + 2  # offset for header rows

        tgt_var = tk.StringVar(value=mapping.target_col if mapping else "")
        src_var = tk.StringVar(value=mapping.source_col if mapping else "(none)")
        xfm_var = tk.StringVar(value=mapping.transform if mapping else "copy")
        conf = mapping.confidence if mapping else 0.0

        # Target column label (read-only — determined by template)
        tgt_lbl = ttk.Label(self._table_frame, text=tgt_var.get() or "(unset)",
                             font=("Segoe UI", 9), foreground="#2c3e50")
        tgt_lbl.grid(row=row_idx, column=0, padx=4, pady=2, sticky="w")

        ttk.Label(self._table_frame, text="←").grid(row=row_idx, column=1, padx=2)

        src_cb = ttk.Combobox(self._table_frame, textvariable=src_var,
                              values=self._source_headers, state="readonly", width=22)
        src_cb.grid(row=row_idx, column=2, padx=4, pady=2, sticky="ew")

        xfm_cb = ttk.Combobox(
            self._table_frame,
            textvariable=xfm_var,
            values=[TRANSFORM_LABELS[t] for t in TRANSFORM_TYPES],
            state="readonly", width=20,
        )
        xfm_cb.grid(row=row_idx, column=3, padx=4, pady=2, sticky="ew")
        # Set display value
        display_label = TRANSFORM_LABELS.get(xfm_var.get(), xfm_var.get())
        xfm_var.set(display_label)

        # Confidence badge
        if conf >= 80:
            badge_color, badge_text = "#27ae60", f"✓ {conf:.0f}%"
        elif conf >= 55:
            badge_color, badge_text = "#f39c12", f"~ {conf:.0f}%"
        else:
            badge_color, badge_text = "#e74c3c", "manual"

        ttk.Label(self._table_frame, text=badge_text,
                  foreground=badge_color, font=("Segoe UI", 8)).grid(
            row=row_idx, column=4, padx=4)

        row_data = {
            "tgt_var": tgt_var,
            "src_var": src_var,
            "xfm_var": xfm_var,
        }
        self._rows.append(row_data)

    # ------------------------------------------------------------------ #
    # Actions
    # ------------------------------------------------------------------ #

    def _auto_suggest(self):
        """Re-run auto-mapping on current source/template headers."""
        from app.core.column_mapper import auto_map_columns
        src_headers = [h for h in self._source_headers if h != "(none)"]
        tgt_headers = self._template_headers
        new_mappings = auto_map_columns(src_headers, tgt_headers)
        self._current_mappings = new_mappings
        self._populate()

    def _save(self):
        """Validate and save the mappings."""
        result: List[ColumnMapping] = []
        for row in self._rows:
            tgt = row["tgt_var"].get().strip()
            src_display = row["src_var"].get()
            src = "" if src_display == "(none)" else src_display

            xfm_label = row["xfm_var"].get()
            # Convert display label back to key
            xfm_key = "copy"
            for k, v in TRANSFORM_LABELS.items():
                if v == xfm_label or k == xfm_label:
                    xfm_key = k
                    break

            if tgt:
                result.append(ColumnMapping(source_col=src, target_col=tgt, transform=xfm_key))

        if not result:
            messagebox.showwarning("No Mappings", "Please add at least one column mapping.",
                                   parent=self._dlg)
            return

        self._result = result
        self._dlg.destroy()
