from __future__ import annotations

"""
spreadsheet.py — Extract deal facts from .xlsx, .xls, .xlsm, and .csv files.

Strategy:
  1. Load the workbook (or parse the CSV).
  2. Scan all cells for label text matching each field's keyword list.
  3. When a label is found, attempt to read the value from the cell(s)
     immediately to the right or below the label.
  4. Return raw candidates keyed by field_key.
"""

import re
from pathlib import Path
from typing import Any

from deal_data.io_utils import coerce_numeric, safe_str
from deal_data.constants import SPREADSHEET_CONFIDENCE

# Source tag used for all candidates from this module
SOURCE = "spreadsheet"

# How far right / down to look for the value next to a label
_SEARCH_RIGHT = 3
_SEARCH_DOWN = 2

# ---------------------------------------------------------------------------
# Sheet / file exclusion lists
# Sheets and files that contain stale comparison data, historical prices,
# or financial projections should NOT be used for S&U / deal-term extraction.
# ---------------------------------------------------------------------------
_EXCLUDED_SHEET_NAMES: frozenset[str] = frozenset({
    "basis", "assumptions", "input", "inputs",
    "rent roll", "rentroll", "rent comp", "rent comps",
    "sale comp", "sale comps", "sales comp", "sales comps",
    "income statement", "income", "p&l", "proforma",
    "cash flow", "cashflow", "cf", "dcf",
    "amort", "amortization", "debt schedule",
    "t12", "t6", "t3", "trailing",
    "market", "demographics", "demographic",
    "costar", "comp", "comps",
    "tax", "expenses", "opex", "operating expenses",
    "depreciation", "cap rate",
    # Analysis / projection sheets — not S&U or deal-level data
    "waterfall", "scenario", "scenarios",
    "acquisition loan schedule", "supplemental loan schedule",
    "refinancing loan schedule",
    "pref. equity", "preferred equity", "pref equity",
})

_EXCLUDED_FILE_KEYWORDS: list[str] = [
    "basis", "comp", "costar", "market report",
    "demographic", "rent roll", "rentroll",
]


def _is_excluded_sheet(sheet_name: str) -> bool:
    """Return True if a sheet name is on the exclusion list."""
    norm = sheet_name.strip().lower()
    if norm in _EXCLUDED_SHEET_NAMES:
        return True
    # Also exclude sheets whose name contains an excluded keyword
    for excl in _EXCLUDED_SHEET_NAMES:
        if excl in norm:
            return True
    return False


def _is_excluded_file(path: Path) -> bool:
    """Return True if a file name suggests it's not a deal-level document."""
    name_lower = path.stem.lower()
    return any(kw in name_lower for kw in _EXCLUDED_FILE_KEYWORDS)


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def extract_from_spreadsheets(
    paths: list[Path],
    field_config: dict[str, dict],
) -> list[dict[str, Any]]:
    """
    Run extraction over every spreadsheet and return a flat list of candidates.

    field_config: combined dict of all field groups from the mapping JSON.
    """
    all_candidates: list[dict[str, Any]] = []
    for path in paths:
        ext = path.suffix.lower()
        if _is_excluded_file(path):
            print(f"  [spreadsheet] SKIPPED (excluded file): {path.name}", flush=True)
            continue
        try:
            print(f"  [spreadsheet] scanning: {path.name}", flush=True)
            if ext == ".csv":
                candidates = _extract_csv(path, field_config)
            elif ext in {".xlsx", ".xls", ".xlsm"}:
                candidates = _extract_excel(path, field_config)
            else:
                continue
        except Exception:
            continue  # Skip any file that errors or hangs unexpectedly
        all_candidates.extend(candidates)
    return all_candidates


# ---------------------------------------------------------------------------
# Excel extraction (openpyxl)
# ---------------------------------------------------------------------------

def _extract_excel(path: Path, field_config: dict[str, dict]) -> list[dict[str, Any]]:
    try:
        from openpyxl import load_workbook  # type: ignore
    except ImportError:
        return []

    try:
        # do NOT use keep_vba=True here — incompatible with read_only and causes hangs
        wb = load_workbook(str(path), data_only=True, read_only=True)
    except Exception:
        return []

    candidates: list[dict[str, Any]] = []
    keyword_map = _build_keyword_map(field_config)

    for sheet_name in wb.sheetnames:
        if _is_excluded_sheet(sheet_name):
            continue
        try:
            ws = wb[sheet_name]
        except Exception:
            continue

        # Build a coordinate→value index for this sheet
        cell_index: dict[tuple[int, int], Any] = {}
        try:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        cell_index[(cell.row, cell.column)] = cell.value
        except Exception:
            continue

        # Scan each cell for keyword labels
        for (row, col), cell_val in cell_index.items():
            if not isinstance(cell_val, str):
                continue
            normalized = _normalize_label(cell_val)
            if not normalized:
                continue

            for field_key, keywords in keyword_map.items():
                cfg = field_config[field_key]
                if not _label_matches_keywords(normalized, keywords):
                    continue

                # Try neighbors: right first, then below
                value = None
                snippet = cell_val
                for dc in range(1, _SEARCH_RIGHT + 1):
                    v = cell_index.get((row, col + dc))
                    if v is not None and str(v).strip():
                        value = v
                        snippet = f'[{sheet_name}]{cell_val} → {v}'
                        break
                if value is None:
                    for dr in range(1, _SEARCH_DOWN + 1):
                        v = cell_index.get((row + dr, col))
                        if v is not None and str(v).strip():
                            value = v
                            snippet = f'[{sheet_name}]{cell_val} → {v}'
                            break

                if value is None:
                    continue

                # Coerce type
                field_type = cfg.get("type", "str")
                coerced = _coerce(value, field_type)

                candidates.append({
                    "field_key": field_key,
                    "value": coerced,
                    "confidence": SPREADSHEET_CONFIDENCE,
                    "raw_snippet": snippet,
                    "source": SOURCE,
                    "source_file": str(path),
                })

    try:
        wb.close()
    except Exception:
        pass

    return candidates


# ---------------------------------------------------------------------------
# CSV extraction
# ---------------------------------------------------------------------------

def _extract_csv(path: Path, field_config: dict[str, dict]) -> list[dict[str, Any]]:
    try:
        import csv
        text = path.read_text(encoding="utf-8", errors="replace")
    except Exception:
        return []

    keyword_map = _build_keyword_map(field_config)
    candidates: list[dict[str, Any]] = []

    import io
    reader = csv.reader(io.StringIO(text))
    rows: list[list[str]] = []
    try:
        for row in reader:
            rows.append(row)
    except Exception:
        pass

    for row_idx, row in enumerate(rows):
        for col_idx, cell in enumerate(row):
            normalized = _normalize_label(cell)
            if not normalized:
                continue
            for field_key, keywords in keyword_map.items():
                cfg = field_config[field_key]
                if not _label_matches_keywords(normalized, keywords):
                    continue
                # Look right in the same row
                value = None
                snippet = cell
                for dc in range(1, _SEARCH_RIGHT + 1):
                    if col_idx + dc < len(row):
                        v = row[col_idx + dc].strip()
                        if v:
                            value = v
                            snippet = f'{cell} → {v}'
                            break
                # Look down in same column
                if value is None:
                    for dr in range(1, _SEARCH_DOWN + 1):
                        if row_idx + dr < len(rows):
                            next_row = rows[row_idx + dr]
                            if col_idx < len(next_row):
                                v = next_row[col_idx].strip()
                                if v:
                                    value = v
                                    snippet = f'{cell} → {v}'
                                    break
                if value is None:
                    continue
                field_type = cfg.get("type", "str")
                coerced = _coerce(value, field_type)
                candidates.append({
                    "field_key": field_key,
                    "value": coerced,
                    "confidence": SPREADSHEET_CONFIDENCE,
                    "raw_snippet": snippet,
                    "source": SOURCE,
                    "source_file": str(path),
                })
    return candidates


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _build_keyword_map(field_config: dict[str, dict]) -> dict[str, list[str]]:
    """Map field_key → list[normalized keyword]."""
    return {
        fk: [kw.lower().strip() for kw in cfg.get("keywords", [])]
        for fk, cfg in field_config.items()
    }


def _normalize_label(text: str) -> str:
    """Lower, collapse whitespace, strip trailing punctuation."""
    t = re.sub(r"[:\-–—/\\]+$", "", text.lower().strip())
    return re.sub(r"\s+", " ", t)


def _label_matches_keywords(normalized: str, keywords: list[str]) -> bool:
    """True if any keyword is an exact or contained match in the label."""
    for kw in keywords:
        if kw == normalized:
            return True
        if kw in normalized:
            return True
        # Partial word overlap (≥ 2 tokens matching)
        kw_tokens = set(kw.split())
        norm_tokens = set(normalized.split())
        if len(kw_tokens) >= 2 and len(kw_tokens & norm_tokens) >= 2:
            return True
    return False


def _coerce(value: Any, field_type: str) -> Any:
    if field_type == "num":
        result = coerce_numeric(value)
        return result
    return safe_str(value) if safe_str(value) else None
