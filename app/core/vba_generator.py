"""
VBA macro generator.
Produces a complete, standalone .bas module that:
  1. Prompts the user to pick a source file
  2. Finds source columns by header name (position-independent)
  3. Copies, transforms, and formats data into a new workbook
  4. Applies all formatting extracted from the template
  5. Saves the output file
"""

import re
from datetime import date
from typing import List

from app.models import PayerConfig, TemplateConfig, ColumnMapping, CellFormat


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def generate_vba_macro(payer: PayerConfig, template: TemplateConfig) -> str:
    """Return a complete VBA module (string) for the given payer config."""
    lines: List[str] = []
    safe_name = _safe_vba_name(payer.name)
    today = date.today().strftime("%Y-%m-%d")

    # ---- Module header ----
    lines += [
        f"' ============================================================",
        f"' VBA Macro: Process_{safe_name}",
        f"' Payer:     {payer.name}",
        f"' Generated: {today} by Template-in-Macro-Out",
        f"'",
        f"' HOW TO USE:",
        f"'   1. Open Excel",
        f"'   2. Press Alt+F11 to open the VBA Editor",
        f"'   3. Insert > Module",
        f"'   4. Paste this entire file into the module",
        f"'   5. Close the VBA Editor",
        f"'   6. Press Alt+F8, select Process_{safe_name}, click Run",
        f"' ============================================================",
        f"",
        f"Option Explicit",
        f"",
    ]

    # ---- Main Sub ----
    lines += _build_main_sub(safe_name, payer.name, payer.column_mappings, template)
    lines.append("")

    # ---- Helper functions ----
    lines += _build_helpers()

    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Sub builder
# ---------------------------------------------------------------------------

def _build_main_sub(
    safe_name: str,
    payer_name: str,
    mappings: List[ColumnMapping],
    tmpl: TemplateConfig,
) -> List[str]:
    L: List[str] = []
    src_hdr_row = tmpl.header_row + 1   # 1-based for VBA
    src_data_row = tmpl.data_start_row + 1
    out_hdr_row = tmpl.header_row + 1
    out_data_row = tmpl.data_start_row + 1

    L += [
        f"Sub Process_{safe_name}()",
        f"    Dim srcWB As Workbook",
        f"    Dim outWB As Workbook",
        f"    Dim srcWS As Worksheet",
        f"    Dim outWS As Worksheet",
        f"    Dim srcFile As String",
        f"    Dim outFile As String",
        f"    Dim lastRow As Long",
        f"    Dim srcRow As Long",
        f"    Dim outRow As Long",
        f"    Dim rowCount As Long",
        f"",
        f"    ' --- Select source file ---",
        f'    srcFile = Application.GetOpenFilename( _',
        f'        "Excel Files (*.xlsx;*.xls;*.csv),*.xlsx;*.xls;*.csv,All Files (*.*),*.*", _',
        f'        1, "Select Source File for {payer_name}")',
        f'    If srcFile = "False" Then',
        f'        MsgBox "No file selected. Cancelled.", vbInformation',
        f'        Exit Sub',
        f'    End If',
        f"",
        f"    Application.ScreenUpdating = False",
        f"    Application.Calculation = xlCalculationManual",
        f"    Application.DisplayAlerts = False",
        f"",
        f"    On Error GoTo ErrorHandler",
        f"",
        f"    ' --- Open source workbook ---",
        f"    Set srcWB = Workbooks.Open(srcFile)",
        f"    Set srcWS = srcWB.Sheets(1)",
        f"",
        f"    ' --- Create output workbook ---",
        f"    Set outWB = Workbooks.Add",
        f"    Set outWS = outWB.Sheets(1)",
        f'    outWS.Name = "{_safe_sheet_name(payer_name)}"',
        f"",
        f"    ' --- Locate source columns by header name (row {src_hdr_row}) ---",
    ]

    # Declare column index variables
    for m in mappings:
        if m.source_col:
            var = _col_var(m.source_col)
            L.append(f"    Dim {var} As Long")
    L.append("")
    for m in mappings:
        if m.source_col:
            var = _col_var(m.source_col)
            L.append(
                f'    {var} = FindColumnByHeader(srcWS, {src_hdr_row}, "{m.source_col}")'
            )
    L.append("")

    # Write headers
    L.append(f"    ' --- Write output headers (row {out_hdr_row}) ---")
    for col in tmpl.columns:
        m_for_col = next((m for m in mappings if m.target_col == col.header), None)
        cr = f"outWS.Cells({out_hdr_row}, {col.index + 1})"
        L.append(f'    {cr}.Value = "{_esc(col.header)}"')
        L += _apply_format_vba(f"    {cr}", col.header_format)
    L.append("")

    # Data loop
    L += [
        f"    ' --- Copy and transform data rows ---",
        f"    lastRow = srcWS.Cells(srcWS.Rows.Count, 1).End(xlUp).Row",
        f"    outRow = {out_data_row}",
        f"    rowCount = 0",
        f"",
        f"    For srcRow = {src_data_row} To lastRow",
        f"        ' Skip entirely blank rows',",
        f"        If IsRowBlank(srcWS, srcRow) Then GoTo NextRow",
        f"",
    ]

    for col in tmpl.columns:
        m = next((x for x in mappings if x.target_col == col.header), None)
        if not m or not m.source_col:
            continue  # unmapped column — leave blank
        var = _col_var(m.source_col)
        cr = f"outWS.Cells(outRow, {col.index + 1})"
        src_val = f"srcWS.Cells(srcRow, {var}).Value"

        L.append(f"        ' Map: {m.source_col} -> {col.header} ({m.transform})")
        L.append(f"        If {var} > 0 Then")
        L += _write_transformed_value(cr, src_val, m.transform, "            ")
        L += _apply_format_vba(f"            {cr}", col.data_format)
        L.append(f"        End If")
        L.append("")

    L += [
        f"        outRow = outRow + 1",
        f"        rowCount = rowCount + 1",
        f"NextRow:",
        f"    Next srcRow",
        f"",
    ]

    # Column widths
    L.append("    ' --- Set column widths ---")
    for col in tmpl.columns:
        if col.width and col.width > 0:
            L.append(f"    outWS.Columns({col.index + 1}).ColumnWidth = {col.width:.2f}")
    L.append("    ' Auto-fit as a safety net then restore template widths")
    L.append("    outWS.Columns.AutoFit")
    for col in tmpl.columns:
        if col.width and col.width > 0:
            L.append(f"    outWS.Columns({col.index + 1}).ColumnWidth = {col.width:.2f}")
    L.append("")

    # Freeze panes
    freeze_cell = f"outWS.Cells({out_data_row}, 1)"
    L += [
        f"    ' --- Freeze header row ---",
        f"    outWS.Activate",
        f"    ActiveWindow.FreezePanes = False",
        f"    {freeze_cell}.Select",
        f"    ActiveWindow.FreezePanes = True",
        f"",
    ]

    # Save
    L += [
        f"    ' --- Save output file ---",
        f"    Dim defaultName As String",
        f'    defaultName = Left(srcFile, InStrRev(srcFile, "\\")) & "{_safe_sheet_name(payer_name)}_output.xlsx"',
        f"    outFile = Application.GetSaveAsFilename( _",
        f'        InitialFileName:=defaultName, _',
        f'        FileFilter:="Excel Workbook (*.xlsx),*.xlsx", _',
        f'        Title:="Save Output File")',
        f'    If outFile <> "False" Then',
        f"        outWB.SaveAs outFile, xlOpenXMLWorkbook",
        f"        MsgBox \"Done! \" & rowCount & \" rows processed.\" & vbCrLf & _",
        f"               \"Output: \" & outFile, vbInformation, \"Complete\"",
        f"    End If",
        f"",
        f"    srcWB.Close SaveChanges:=False",
        f"    Application.ScreenUpdating = True",
        f"    Application.Calculation = xlCalculationAutomatic",
        f"    Application.DisplayAlerts = True",
        f"    Exit Sub",
        f"",
        f"ErrorHandler:",
        f"    Application.ScreenUpdating = True",
        f"    Application.Calculation = xlCalculationAutomatic",
        f"    Application.DisplayAlerts = True",
        f"    MsgBox \"Error \" & Err.Number & \": \" & Err.Description, vbCritical, \"Error\"",
        f"    On Error Resume Next",
        f"    If Not srcWB Is Nothing Then srcWB.Close False",
        f"End Sub",
    ]

    return L


# ---------------------------------------------------------------------------
# Value transform snippets
# ---------------------------------------------------------------------------

def _write_transformed_value(cr: str, src_val: str, transform: str, indent: str) -> List[str]:
    L = []
    if transform == "currency":
        L += [
            f"{indent}Dim v_{cr[-2:].strip()} As Variant",
            f"{indent}v_{cr[-2:].strip()} = {src_val}",
            f"{indent}If IsNumeric(v_{cr[-2:].strip()}) Then",
            f"{indent}    {cr}.Value = CDbl(v_{cr[-2:].strip()})",
            f'{indent}    {cr}.NumberFormat = "$#,##0.00"',
            f"{indent}Else",
            f"{indent}    {cr}.Value = v_{cr[-2:].strip()}",
            f"{indent}End If",
        ]
    elif transform == "date":
        L += [
            f"{indent}On Error Resume Next",
            f"{indent}{cr}.Value = CDate({src_val})",
            f'{indent}{cr}.NumberFormat = "mm/dd/yyyy"",',
            f"{indent}If Err.Number <> 0 Then",
            f"{indent}    {cr}.Value = {src_val}",
            f"{indent}    Err.Clear",
            f"{indent}End If",
            f"{indent}On Error GoTo ErrorHandler",
        ]
    elif transform == "percentage":
        L += [
            f"{indent}If IsNumeric({src_val}) Then",
            f"{indent}    {cr}.Value = CDbl({src_val})",
            f'{indent}    {cr}.NumberFormat = "0.00%"',
            f"{indent}Else",
            f"{indent}    {cr}.Value = {src_val}",
            f"{indent}End If",
        ]
    elif transform in ("text_id", "text"):
        L += [
            f"{indent}{cr}.Value = CStr({src_val})",
            f'{indent}{cr}.NumberFormat = "@"',
        ]
    elif transform == "integer":
        L += [
            f"{indent}If IsNumeric({src_val}) Then",
            f"{indent}    {cr}.Value = CLng({src_val})",
            f"{indent}Else",
            f"{indent}    {cr}.Value = {src_val}",
            f"{indent}End If",
        ]
    else:  # copy
        L.append(f"{indent}{cr}.Value = {src_val}")
    return L


# ---------------------------------------------------------------------------
# Format application snippet
# ---------------------------------------------------------------------------

def _apply_format_vba(cr_prefix: str, fmt: CellFormat) -> List[str]:
    """Return VBA lines to format a cell reference (cr_prefix is 'outWS.Cells(r,c)')."""
    L = []
    cr = cr_prefix.strip()

    # Font
    rgb = _argb_to_rgb_vba(fmt.font_color)
    L.append(f"        With {cr}.Font")
    L.append(f'            .Name = "{fmt.font_name}"')
    L.append(f"            .Size = {fmt.font_size}")
    L.append(f"            .Bold = {'True' if fmt.bold else 'False'}")
    L.append(f"            .Italic = {'True' if fmt.italic else 'False'}")
    L.append(f"            .Underline = {'xlUnderlineStyleSingle' if fmt.underline else 'xlUnderlineStyleNone'}")
    L.append(f"            .Color = {rgb}")
    L.append(f"        End With")

    # Fill
    if fmt.bg_color:
        bg_rgb = _argb_to_rgb_vba(fmt.bg_color)
        L.append(f"        {cr}.Interior.Color = {bg_rgb}")

    # Number format
    if fmt.number_format and fmt.number_format != "General":
        L.append(f'        {cr}.NumberFormat = "{_esc(fmt.number_format)}"')

    # Alignment
    L.append(f"        {cr}.HorizontalAlignment = {_vba_halign(fmt.h_align)}")
    L.append(f"        {cr}.VerticalAlignment = {_vba_valign(fmt.v_align)}")
    L.append(f"        {cr}.WrapText = {'True' if fmt.wrap_text else 'False'}")
    if fmt.indent:
        L.append(f"        {cr}.IndentLevel = {fmt.indent}")

    # Borders
    for side, style, color_attr in [
        ("xlEdgeLeft",   fmt.border_left,   fmt.border_left_color),
        ("xlEdgeRight",  fmt.border_right,  fmt.border_right_color),
        ("xlEdgeTop",    fmt.border_top,    fmt.border_top_color),
        ("xlEdgeBottom", fmt.border_bottom, fmt.border_bottom_color),
    ]:
        if style:
            line_style, weight = _vba_border_style(style)
            clr = _argb_to_rgb_vba(color_attr)
            L.append(f"        With {cr}.Borders({side})")
            L.append(f"            .LineStyle = {line_style}")
            L.append(f"            .Weight = {weight}")
            L.append(f"            .Color = {clr}")
            L.append(f"        End With")

    return L


# ---------------------------------------------------------------------------
# Helper functions (appended at bottom of .bas file)
# ---------------------------------------------------------------------------

def _build_helpers() -> List[str]:
    return [
        "' ============================================================",
        "' Helper Functions",
        "' ============================================================",
        "",
        "' Find column index by header name (case-insensitive). Returns 0 if not found.",
        "Function FindColumnByHeader(ws As Worksheet, headerRow As Long, headerName As String) As Long",
        "    Dim lastCol As Long, i As Long",
        "    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column",
        "    For i = 1 To lastCol",
        "        If Trim(LCase(CStr(ws.Cells(headerRow, i).Value))) = Trim(LCase(headerName)) Then",
        "            FindColumnByHeader = i",
        "            Exit Function",
        "        End If",
        "    Next i",
        "    FindColumnByHeader = 0",
        "End Function",
        "",
        "' Returns True if all cells in the row are blank.",
        "Function IsRowBlank(ws As Worksheet, rowNum As Long) As Boolean",
        "    Dim lastCol As Long, i As Long",
        "    lastCol = ws.Cells(rowNum, ws.Columns.Count).End(xlToLeft).Column",
        "    If lastCol <= 1 And ws.Cells(rowNum, 1).Value = \"\" Then",
        "        IsRowBlank = True",
        "        Exit Function",
        "    End If",
        "    For i = 1 To lastCol",
        "        If ws.Cells(rowNum, i).Value <> \"\" Then",
        "            IsRowBlank = False",
        "            Exit Function",
        "        End If",
        "    Next i",
        "    IsRowBlank = True",
        "End Function",
        "",
    ]


# ---------------------------------------------------------------------------
# VBA constant helpers
# ---------------------------------------------------------------------------

def _vba_halign(align: str) -> str:
    return {
        "left":    "xlHAlignLeft",
        "center":  "xlHAlignCenter",
        "right":   "xlHAlignRight",
        "justify": "xlHAlignJustify",
        "fill":    "xlHAlignFill",
    }.get((align or "").lower(), "xlHAlignGeneral")


def _vba_valign(align: str) -> str:
    return {
        "top":    "xlVAlignTop",
        "center": "xlVAlignCenter",
        "bottom": "xlVAlignBottom",
    }.get((align or "").lower(), "xlVAlignBottom")


def _vba_border_style(style: str):
    """Returns (LineStyle VBA constant, Weight VBA constant)."""
    mapping = {
        "thin":              ("xlContinuous", "xlThin"),
        "medium":            ("xlContinuous", "xlMedium"),
        "thick":             ("xlContinuous", "xlThick"),
        "hair":              ("xlHair",       "xlHairline"),
        "dashed":            ("xlDash",       "xlThin"),
        "dotted":            ("xlDot",        "xlThin"),
        "double":            ("xlDouble",     "xlThin"),
        "mediumDashed":      ("xlDash",       "xlMedium"),
        "dashDot":           ("xlDashDot",    "xlThin"),
        "mediumDashDot":     ("xlDashDot",    "xlMedium"),
        "dashDotDot":        ("xlDashDotDot", "xlThin"),
        "mediumDashDotDot":  ("xlDashDotDot", "xlMedium"),
        "slantDashDot":      ("xlSlantDashDot", "xlMedium"),
    }
    return mapping.get(style, ("xlContinuous", "xlThin"))


def _argb_to_rgb_vba(argb: str) -> str:
    """Convert ARGB hex 'FF1F2F3F' to VBA RGB(r, g, b) call."""
    argb = argb.lstrip("#") if argb else "FF000000"
    if len(argb) == 8:
        r = int(argb[2:4], 16)
        g = int(argb[4:6], 16)
        b = int(argb[6:8], 16)
    elif len(argb) == 6:
        r = int(argb[0:2], 16)
        g = int(argb[2:4], 16)
        b = int(argb[4:6], 16)
    else:
        r, g, b = 0, 0, 0
    return f"RGB({r}, {g}, {b})"


def _safe_vba_name(name: str) -> str:
    """Convert payer name to a valid VBA identifier."""
    s = re.sub(r"[^A-Za-z0-9_]", "_", name)
    if s and s[0].isdigit():
        s = "P_" + s
    return s or "Payer"


def _safe_sheet_name(name: str) -> str:
    """Max 31 chars, no special characters for sheet name."""
    s = re.sub(r"[/\\?*\[\]:']", "_", name)[:31]
    return s or "Sheet1"


def _col_var(col_name: str) -> str:
    """Convert a column name to a valid VBA variable name."""
    s = re.sub(r"[^A-Za-z0-9]", "_", col_name)
    return f"col_{s[:20]}"


def _esc(s: str) -> str:
    """Escape a string for VBA (double internal quotes)."""
    return s.replace('"', '""')
