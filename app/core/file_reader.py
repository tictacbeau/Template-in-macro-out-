"""
Multi-format file reader.
Supports: .xlsx, .xls (real), .xls (HTML disguised as xls), .csv
Returns a normalized list of dicts: [{"Col A": val, "Col B": val, ...}, ...]
"""

import os
import csv
import io
from typing import List, Dict, Any, Tuple


# ---------------------------------------------------------------------------
# Format detection
# ---------------------------------------------------------------------------

def detect_format(path: str) -> str:
    """
    Returns one of: 'xlsx', 'xls', 'xls_html', 'csv', 'unknown'
    """
    ext = os.path.splitext(path)[1].lower()

    if ext == ".csv":
        return "csv"

    if ext in (".xlsx", ".xlsm", ".xlam"):
        return "xlsx"

    if ext in (".xls", ".xlt"):
        # Peek at file bytes to detect HTML content
        try:
            with open(path, "rb") as f:
                header_bytes = f.read(1024).lower()
            if any(sig in header_bytes for sig in [b"<html", b"<!doctype", b"<table", b"<thead"]):
                return "xls_html"
        except OSError:
            pass
        return "xls"

    return "unknown"


# ---------------------------------------------------------------------------
# Readers
# ---------------------------------------------------------------------------

def read_xlsx(path: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    """Read .xlsx file using openpyxl."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    return _rows_to_dicts(rows)


def read_xls(path: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    """Read old-format .xls using xlrd 1.2.0."""
    try:
        import xlrd
        wb = xlrd.open_workbook(path)
        ws = wb.sheet_by_index(0)
        rows = []
        for r in range(ws.nrows):
            row = []
            for c in range(ws.ncols):
                cell = ws.cell(r, c)
                # Convert xlrd cell types to Python values
                if cell.ctype == xlrd.XL_CELL_DATE:
                    import datetime
                    val = xlrd.xldate_as_datetime(cell.value, wb.datemode)
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    val = bool(cell.value)
                elif cell.ctype == xlrd.XL_CELL_ERROR:
                    val = None
                else:
                    val = cell.value
                row.append(val)
            rows.append(tuple(row))
        return _rows_to_dicts(rows)
    except ImportError:
        raise RuntimeError(
            "xlrd is not installed. Run: pip install xlrd==1.2.0"
        )


def read_xls_html(path: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    """Read an .xls file that is actually an HTML table."""
    try:
        from bs4 import BeautifulSoup
    except ImportError:
        raise RuntimeError("beautifulsoup4 is not installed. Run: pip install beautifulsoup4 lxml")

    with open(path, "rb") as f:
        content = f.read()

    soup = BeautifulSoup(content, "lxml")
    table = soup.find("table")
    if not table:
        raise ValueError(f"No <table> found in HTML file: {path}")

    rows = []
    for tr in table.find_all("tr"):
        cells = [td.get_text(strip=True) for td in tr.find_all(["td", "th"])]
        if cells:
            rows.append(cells)

    return _rows_to_dicts(rows)


def read_csv(path: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    """Read CSV file, auto-detecting delimiter."""
    with open(path, newline="", encoding="utf-8-sig") as f:
        sample = f.read(4096)
        f.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",\t|;")
        except csv.Error:
            dialect = csv.excel
        reader = csv.reader(f, dialect)
        rows = list(reader)
    return _rows_to_dicts(rows)


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def read_file(path: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    """
    Detect format and read file.
    Returns (headers, rows) where rows is a list of dicts keyed by header.
    Raises ValueError on unsupported format or read error.
    """
    fmt = detect_format(path)
    if fmt == "xlsx":
        return read_xlsx(path)
    elif fmt == "xls":
        return read_xls(path)
    elif fmt == "xls_html":
        return read_xls_html(path)
    elif fmt == "csv":
        return read_csv(path)
    else:
        raise ValueError(f"Unsupported file format: {os.path.splitext(path)[1]}")


def get_headers(path: str) -> List[str]:
    """Return only the header row from a file (for quick column inspection)."""
    headers, _ = read_file(path)
    return headers


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _find_header_row(rows: list) -> int:
    """
    Heuristic: find the row with the most non-empty string cells.
    Checks first 6 rows only.
    Returns 0-based row index.
    """
    best_row = 0
    best_score = -1
    for i, row in enumerate(rows[:6]):
        score = sum(1 for cell in row if cell is not None and str(cell).strip() != "")
        if score > best_score:
            best_score = score
            best_row = i
    return best_row


def _rows_to_dicts(
    rows: list,
) -> Tuple[List[str], List[Dict[str, Any]]]:
    """
    Given a list of raw rows (tuples/lists), find the header row and
    return (headers, list_of_dicts).
    Empty rows and rows where all cells are None/blank are skipped.
    """
    if not rows:
        return [], []

    # Filter completely empty rows first
    non_empty = [(i, r) for i, r in enumerate(rows) if any(c is not None and str(c).strip() for c in r)]
    if not non_empty:
        return [], []

    # Find header row within first 6 non-empty rows
    sample = [r for _, r in non_empty[:6]]
    hdr_idx_in_sample = _find_header_row(sample)
    actual_hdr_idx = non_empty[hdr_idx_in_sample][0]

    raw_headers = [str(c).strip() if c is not None else "" for c in rows[actual_hdr_idx]]

    # De-duplicate blank/None headers
    headers = []
    seen: Dict[str, int] = {}
    for h in raw_headers:
        if not h:
            h = f"Column_{len(headers)+1}"
        if h in seen:
            seen[h] += 1
            h = f"{h}_{seen[h]}"
        else:
            seen[h] = 0
        headers.append(h)

    # Build data rows (everything after header row, skipping empties)
    result = []
    for i, row in enumerate(rows):
        if i <= actual_hdr_idx:
            continue
        padded = list(row) + [None] * (len(headers) - len(row))
        record = {headers[j]: padded[j] for j in range(len(headers))}
        # Skip rows where every value is None or blank
        if all(v is None or str(v).strip() == "" for v in record.values()):
            continue
        result.append(record)

    return headers, result
