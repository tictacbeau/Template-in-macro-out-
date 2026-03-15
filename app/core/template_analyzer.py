"""
Template analyzer: reads a formatted .xlsx file and extracts:
  - Column headers and their positions
  - Per-column data formatting (font, size, color, number format, borders, etc.)
  - Header row formatting
  - Column widths
  - Row height
Returns a TemplateConfig object ready to be stored in payer config.
"""

import os
from typing import Optional
import openpyxl
from openpyxl.utils import get_column_letter

from app.models import CellFormat, TemplateColumn, TemplateConfig


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def analyze_template(path: str) -> TemplateConfig:
    """
    Open an xlsx file and extract structure + formatting.
    Returns a TemplateConfig.
    Raises ValueError if the file cannot be analyzed.
    """
    if not os.path.exists(path):
        raise ValueError(f"Template file not found: {path}")

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    cfg = TemplateConfig()
    cfg.file_path = path
    cfg.sheet_name = ws.title or "Sheet1"

    # Find the header row (heuristic: row with most non-empty string cells, first 8 rows)
    all_rows = list(ws.iter_rows())
    if not all_rows:
        raise ValueError("Template file appears to be empty.")

    hdr_row_idx = _find_header_row(all_rows)
    cfg.header_row = hdr_row_idx
    cfg.data_start_row = hdr_row_idx + 1

    header_row_cells = all_rows[hdr_row_idx]

    # Default row height from data rows if available
    if hdr_row_idx + 1 < len(all_rows):
        data_row_dim = ws.row_dimensions.get(hdr_row_idx + 2)  # 1-based
        cfg.row_height = data_row_dim.height if (data_row_dim and data_row_dim.height) else 15.0
    else:
        cfg.row_height = 15.0

    # Extract columns from header row
    columns = []
    for col_idx, cell in enumerate(header_row_cells):
        header_text = str(cell.value).strip() if cell.value is not None else ""
        if not header_text:
            continue  # skip blank header columns

        col = TemplateColumn(header=header_text, index=col_idx)

        # Column width
        col_letter = get_column_letter(col_idx + 1)
        col_dim = ws.column_dimensions.get(col_letter)
        col.width = col_dim.width if (col_dim and col_dim.width) else 15.0

        # Header cell formatting
        col.header_format = _extract_cell_format(cell)

        # Data cell formatting: use the first data row's cell at this column
        data_fmt = CellFormat()
        for data_row in all_rows[hdr_row_idx + 1:]:
            if col_idx < len(data_row) and data_row[col_idx].value is not None:
                data_fmt = _extract_cell_format(data_row[col_idx])
                # If number format is still General, check more rows
                if data_fmt.number_format not in ("General", "@", None):
                    break
                # Also check for borders / alignment even if value is None-like
                if (data_fmt.border_left or data_fmt.border_right or
                        data_fmt.border_top or data_fmt.border_bottom):
                    break
        col.data_format = data_fmt

        columns.append(col)

    cfg.columns = columns
    wb.close()
    return cfg


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _find_header_row(all_rows: list) -> int:
    """
    Among the first 8 rows, return the index of the row with the most
    non-empty string (text) cells. Prefer earlier rows on tie.
    """
    best_idx = 0
    best_score = -1
    for i, row in enumerate(all_rows[:8]):
        score = 0
        for cell in row:
            v = cell.value
            if v is not None and isinstance(v, str) and v.strip():
                score += 1
        if score > best_score:
            best_score = score
            best_idx = i
    return best_idx


def _extract_cell_format(cell) -> CellFormat:
    """Convert openpyxl cell attributes to a CellFormat dataclass."""
    fmt = CellFormat()

    # ---- Font ----
    if cell.font:
        fmt.font_name = cell.font.name or "Calibri"
        fmt.font_size = float(cell.font.size) if cell.font.size else 11.0
        fmt.bold = bool(cell.font.bold)
        fmt.italic = bool(cell.font.italic)
        fmt.underline = bool(cell.font.underline and cell.font.underline != "none")
        if cell.font.color:
            clr = _resolve_color(cell.font.color)
            if clr:
                fmt.font_color = clr

    # ---- Fill ----
    if cell.fill and cell.fill.fill_type and cell.fill.fill_type != "none":
        fg = cell.fill.fgColor
        if fg:
            clr = _resolve_color(fg)
            if clr and clr not in ("FF000000", "00000000", "FFFFFFFF"):
                fmt.bg_color = clr

    # ---- Number format ----
    fmt.number_format = cell.number_format or "General"

    # ---- Alignment ----
    if cell.alignment:
        fmt.h_align = cell.alignment.horizontal or "general"
        fmt.v_align = cell.alignment.vertical or "bottom"
        fmt.wrap_text = bool(cell.alignment.wrap_text)
        fmt.indent = int(cell.alignment.indent or 0)

    # ---- Borders ----
    if cell.border:
        b = cell.border
        if b.left and b.left.border_style:
            fmt.border_left = b.left.border_style
            if b.left.color:
                c = _resolve_color(b.left.color)
                if c:
                    fmt.border_left_color = c
        if b.right and b.right.border_style:
            fmt.border_right = b.right.border_style
            if b.right.color:
                c = _resolve_color(b.right.color)
                if c:
                    fmt.border_right_color = c
        if b.top and b.top.border_style:
            fmt.border_top = b.top.border_style
            if b.top.color:
                c = _resolve_color(b.top.color)
                if c:
                    fmt.border_top_color = c
        if b.bottom and b.bottom.border_style:
            fmt.border_bottom = b.bottom.border_style
            if b.bottom.color:
                c = _resolve_color(b.bottom.color)
                if c:
                    fmt.border_bottom_color = c

    return fmt


def _resolve_color(color_obj) -> Optional[str]:
    """
    Convert an openpyxl Color object to an ARGB hex string (e.g. 'FF1F2F3F').
    Returns None if the color cannot be determined (theme colors, etc.).
    """
    if color_obj is None:
        return None
    try:
        if color_obj.type == "rgb":
            rgb = color_obj.rgb
            if rgb and rgb != "00000000":
                return rgb.upper()
        # Theme / indexed colors — we skip these (too complex without theme file)
    except Exception:
        pass
    return None
