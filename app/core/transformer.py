"""
Transformer: takes source data + payer config and writes a fully formatted .xlsx output file.
Uses openpyxl to reproduce the exact formatting extracted from the template.
"""

import os
import re
import datetime
from typing import Any, Dict, List, Optional

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from app.models import CellFormat, ColumnMapping, PayerConfig, TemplateConfig, TemplateColumn


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def transform_and_write(
    source_rows: List[Dict[str, Any]],
    payer: PayerConfig,
    output_path: str,
) -> int:
    """
    Apply column mappings + template formatting and write output to output_path.
    Returns the number of data rows written.
    Raises ValueError on configuration problems.
    """
    tmpl = payer.template_config
    if not tmpl:
        raise ValueError("No template configuration found for payer.")
    if not payer.column_mappings:
        raise ValueError("No column mappings configured for payer.")

    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = tmpl.sheet_name[:31] or payer.name[:31]

    # Write header row
    hdr_row_1based = tmpl.header_row + 1
    for col in tmpl.columns:
        cell = ws.cell(row=hdr_row_1based, column=col.index + 1, value=col.header)
        _apply_format(cell, col.header_format)

    # Set column widths
    for col in tmpl.columns:
        if col.width and col.width > 0:
            ws.column_dimensions[get_column_letter(col.index + 1)].width = col.width

    # Set default row height
    if tmpl.row_height and tmpl.row_height > 0:
        ws.sheet_format.defaultRowHeight = tmpl.row_height
        ws.sheet_format.customHeight = True

    # Build source-col -> mapping lookup
    mapping_by_target = {m.target_col: m for m in payer.column_mappings}

    # Write data rows
    data_row_1based = tmpl.data_start_row + 1
    rows_written = 0

    for src_row in source_rows:
        out_row = data_row_1based + rows_written
        for col in tmpl.columns:
            mapping = mapping_by_target.get(col.header)
            if not mapping or not mapping.source_col:
                continue
            raw_value = src_row.get(mapping.source_col)
            value = _apply_transform(raw_value, mapping.transform)
            cell = ws.cell(row=out_row, column=col.index + 1, value=value)
            # Apply data format from template, then override number format for transforms
            _apply_format(cell, col.data_format)
            _override_number_format(cell, mapping.transform, col.data_format.number_format)

        # Set row height
        if tmpl.row_height and tmpl.row_height > 0:
            ws.row_dimensions[out_row].height = tmpl.row_height

        rows_written += 1

    # Freeze header row
    ws.freeze_panes = ws.cell(row=data_row_1based, column=1)

    wb.save(output_path)
    return rows_written


# ---------------------------------------------------------------------------
# Value transformation
# ---------------------------------------------------------------------------

def _apply_transform(value: Any, transform: str) -> Any:
    """Convert a raw source value to the appropriate Python type for the target cell."""
    if value is None or (isinstance(value, str) and not value.strip()):
        return None

    if transform == "currency":
        return _to_float(value)

    if transform == "date":
        return _to_date(value)

    if transform == "percentage":
        v = _to_float(value)
        if v is not None and v > 1.0:
            # Looks like it's stored as e.g. 85.5 (meaning 85.5%), normalize to 0-1
            return v / 100.0
        return v

    if transform == "integer":
        return _to_int(value)

    if transform in ("text_id", "text"):
        return str(value).strip()

    # "copy" — try to preserve type
    return value


def _override_number_format(cell, transform: str, template_fmt: str):
    """
    If the template already has a meaningful number format, keep it.
    Otherwise apply sensible defaults per transform type.
    """
    has_template_fmt = template_fmt and template_fmt not in ("General", "@", None)
    if has_template_fmt:
        return  # template format wins

    defaults = {
        "currency":   '$#,##0.00',
        "date":       'mm/dd/yyyy',
        "percentage": '0.00%',
        "text_id":    '@',
        "text":       '@',
        "integer":    '#,##0',
    }
    fmt = defaults.get(transform)
    if fmt:
        cell.number_format = fmt


def _to_float(value: Any) -> Optional[float]:
    try:
        if isinstance(value, (int, float)):
            return float(value)
        s = re.sub(r"[\$,\s]", "", str(value).strip())
        return float(s)
    except (ValueError, TypeError):
        return None


def _to_int(value: Any) -> Optional[int]:
    f = _to_float(value)
    return int(round(f)) if f is not None else None


def _to_date(value: Any) -> Optional[datetime.date]:
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value
    try:
        s = str(value).strip()
        for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%m-%d-%Y", "%m/%d/%y", "%Y/%m/%d", "%d/%m/%Y"):
            try:
                return datetime.datetime.strptime(s, fmt).date()
            except ValueError:
                continue
    except Exception:
        pass
    return None


# ---------------------------------------------------------------------------
# Formatting application
# ---------------------------------------------------------------------------

def _apply_format(cell, fmt: CellFormat):
    """Apply a CellFormat to an openpyxl cell."""
    # Font
    font_color = _normalize_color(fmt.font_color) or "000000"
    cell.font = Font(
        name=fmt.font_name or "Calibri",
        size=fmt.font_size or 11,
        bold=fmt.bold,
        italic=fmt.italic,
        underline="single" if fmt.underline else None,
        color=font_color,
    )

    # Fill
    if fmt.bg_color:
        bg = _normalize_color(fmt.bg_color)
        if bg:
            cell.fill = PatternFill(fill_type="solid", fgColor=bg)

    # Number format
    if fmt.number_format:
        cell.number_format = fmt.number_format

    # Alignment
    cell.alignment = Alignment(
        horizontal=fmt.h_align or "general",
        vertical=fmt.v_align or "bottom",
        wrap_text=fmt.wrap_text,
        indent=fmt.indent or 0,
    )

    # Borders
    cell.border = Border(
        left=_make_side(fmt.border_left, fmt.border_left_color),
        right=_make_side(fmt.border_right, fmt.border_right_color),
        top=_make_side(fmt.border_top, fmt.border_top_color),
        bottom=_make_side(fmt.border_bottom, fmt.border_bottom_color),
    )


def _make_side(style: Optional[str], color_str: Optional[str] = None) -> Side:
    if not style:
        return Side()
    clr = _normalize_color(color_str) if color_str else None
    return Side(style=style, color=clr) if clr else Side(style=style)


def _normalize_color(argb: Optional[str]) -> Optional[str]:
    """Normalize ARGB hex to 6-char RGB for openpyxl (strips alpha if present)."""
    if not argb:
        return None
    s = argb.lstrip("#").upper()
    if len(s) == 8:
        # ARGB — strip alpha
        return s[2:]
    if len(s) == 6:
        return s
    return None
