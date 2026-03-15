"""
Column mapper: auto-suggest mappings from source column headers to template headers.
Uses rapidfuzz for fuzzy string matching.
Also infers the best transform type (currency, date, percentage, text_id, etc.)
from the column name and a sample of values.
"""

import re
from typing import List, Optional, Any, Dict
from app.models import ColumnMapping, TRANSFORM_TYPES


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def auto_map_columns(
    source_headers: List[str],
    template_headers: List[str],
    source_sample_rows: Optional[List[Dict[str, Any]]] = None,
    score_cutoff: float = 55.0,
) -> List[ColumnMapping]:
    """
    Auto-suggest mappings from source headers → template headers.
    Returns a list of ColumnMapping with .confidence populated.
    Template columns with no confident match are still included with source_col="".
    """
    try:
        from rapidfuzz import process, fuzz
        use_rapidfuzz = True
    except ImportError:
        use_rapidfuzz = False

    mappings: List[ColumnMapping] = []
    used_sources: set = set()

    for tgt in template_headers:
        best_src = ""
        best_score = 0.0

        if use_rapidfuzz:
            result = process.extractOne(
                tgt,
                [s for s in source_headers if s not in used_sources],
                scorer=fuzz.WRatio,
                score_cutoff=score_cutoff,
            )
            if result:
                best_src, best_score, _ = result
        else:
            # Fallback: use difflib
            import difflib
            candidates = [s for s in source_headers if s not in used_sources]
            matches = difflib.get_close_matches(tgt, candidates, n=1, cutoff=score_cutoff / 100)
            if matches:
                best_src = matches[0]
                best_score = difflib.SequenceMatcher(None, tgt.lower(), best_src.lower()).ratio() * 100

        if best_src:
            used_sources.add(best_src)

        transform = infer_transform(
            column_name=tgt,
            source_col_name=best_src,
            sample_values=_sample_values(source_sample_rows, best_src) if source_sample_rows else [],
        )

        mappings.append(ColumnMapping(
            source_col=best_src,
            target_col=tgt,
            transform=transform,
            confidence=round(best_score, 1),
        ))

    return mappings


def infer_transform(
    column_name: str,
    source_col_name: str = "",
    sample_values: Optional[List[Any]] = None,
) -> str:
    """
    Guess the appropriate transform type from column name and sample values.
    Returns one of TRANSFORM_TYPES.
    """
    name_lower = (column_name + " " + source_col_name).lower()

    # ID / code patterns — must stay as text
    id_patterns = [
        r"\bnpi\b", r"\bssn\b", r"\bein\b", r"\btin\b", r"\bid\b",
        r"\bcode\b", r"\bzip\b", r"\bphone\b", r"\bfax\b",
        r"claim\s*#", r"claim\s*num", r"member\s*id", r"group\s*num",
        r"provider\s*id", r"rx\s*num", r"policy", r"\bref\b",
    ]
    for p in id_patterns:
        if re.search(p, name_lower):
            return "text_id"

    # Date patterns
    date_patterns = [r"\bdate\b", r"\bdos\b", r"\bdob\b", r"\bservice\b"]
    for p in date_patterns:
        if re.search(p, name_lower):
            return "date"

    # Currency / amount patterns
    currency_patterns = [
        r"\bamount\b", r"\bamt\b", r"\bpaid\b", r"\bbill", r"\bcharge",
        r"\ballowed\b", r"\bdeduct", r"\bcopay\b", r"\bcoins", r"\bcost\b",
        r"\bprice\b", r"\btotal\b", r"\bbalance\b", r"\bremit",
    ]
    for p in currency_patterns:
        if re.search(p, name_lower):
            return "currency"

    # Percentage
    pct_patterns = [r"\bpercent", r"\brate\b", r"\bpct\b", r"\b%\b"]
    for p in pct_patterns:
        if re.search(p, name_lower):
            return "percentage"

    # Check sample values if available
    if sample_values:
        non_null = [v for v in sample_values if v is not None and str(v).strip()]
        if non_null:
            detected = _detect_from_values(non_null)
            if detected:
                return detected

    return "copy"


def _detect_from_values(values: List[Any]) -> Optional[str]:
    """Detect transform type from a sample of actual values."""
    import datetime

    currency_re = re.compile(r"^\$?-?[\d,]+(\.\d{1,2})?$")
    date_re = re.compile(
        r"^\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4}$|^\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2}$"
    )
    pct_re = re.compile(r"^-?[\d.]+\s*%$")

    currency_count = date_count = pct_count = 0
    for v in values[:20]:
        if isinstance(v, (datetime.datetime, datetime.date)):
            date_count += 1
            continue
        s = str(v).strip()
        if currency_re.match(s):
            currency_count += 1
        elif date_re.match(s):
            date_count += 1
        elif pct_re.match(s):
            pct_count += 1

    n = len(values[:20])
    if date_count / n > 0.6:
        return "date"
    if currency_count / n > 0.6:
        return "currency"
    if pct_count / n > 0.6:
        return "percentage"
    return None


def _sample_values(rows: List[Dict[str, Any]], col_name: str) -> List[Any]:
    if not col_name:
        return []
    return [r.get(col_name) for r in rows[:30] if r.get(col_name) is not None]
