from __future__ import annotations

"""
resolver.py — Merge candidates from all sources into a single ExtractedField per
field_key, applying source priority and flagging conflicts.

Source priority (highest → lowest): spreadsheet → om → email
"""

from typing import Any

from deal_data.constants import (
    NUMERIC_CONFLICT_TOLERANCE,
    SOURCE_PRIORITY,
)
from deal_data.schemas import ExtractedField


# ---------------------------------------------------------------------------
# Main resolution function
# ---------------------------------------------------------------------------

def resolve_fields(
    candidates: list[dict[str, Any]],
    field_config: dict[str, dict],
) -> list[ExtractedField]:
    """
    Given all raw candidates (from all sources), produce one ExtractedField
    per field_key.  Fields with no candidates get a 'none' placeholder.
    """
    # Group by field_key
    by_field: dict[str, list[dict[str, Any]]] = {fk: [] for fk in field_config}
    for cand in candidates:
        fk = cand.get("field_key", "")
        if fk in by_field:
            by_field[fk].append(cand)

    resolved: list[ExtractedField] = []
    for field_key, hits in by_field.items():
        cfg = field_config[field_key]
        ef = _resolve_single_field(field_key, cfg, hits)
        resolved.append(ef)

    return resolved


# ---------------------------------------------------------------------------
# Per-field resolution logic
# ---------------------------------------------------------------------------

def _resolve_single_field(
    field_key: str,
    cfg: dict[str, Any],
    hits: list[dict[str, Any]],
) -> ExtractedField:
    label = cfg.get("label", field_key)
    cell = cfg.get("cell", "")
    field_type = cfg.get("type", "str")

    if not hits:
        return ExtractedField(
            field_key=field_key,
            label=label,
            cell=cell,
            value=None,
            source="none",
            confidence=0.0,
        )

    # Sort hits by source priority (lower index = higher priority), then confidence desc
    def sort_key(h: dict[str, Any]) -> tuple[int, float]:
        src = h.get("source", "email")
        priority = SOURCE_PRIORITY.index(src) if src in SOURCE_PRIORITY else 99
        return (priority, -h.get("confidence", 0.0))

    hits_sorted = sorted(hits, key=sort_key)
    best = hits_sorted[0]

    # Check for conflicts across all unique (source, value) pairs
    conflict_details: list[dict[str, Any]] = []
    unique_values: list[tuple[str, Any]] = []  # (source, value)

    for h in hits_sorted:
        h_src = h.get("source", "")
        h_val = h.get("value")
        # Only add if this (source, value) is meaningfully different from best
        if _values_differ(best["value"], h_val, field_type):
            conflict_details.append({
                "source": h_src,
                "value": h_val,
                "confidence": h.get("confidence", 0.0),
                "raw_snippet": h.get("raw_snippet", ""),
                "source_file": h.get("source_file", ""),
            })

    has_conflict = len(conflict_details) > 0

    return ExtractedField(
        field_key=field_key,
        label=label,
        cell=cell,
        value=best["value"],
        source=best.get("source", "none"),
        confidence=best.get("confidence", 0.0),
        raw_snippet=best.get("raw_snippet", ""),
        has_conflict=has_conflict,
        conflict_details=conflict_details,
    )


# ---------------------------------------------------------------------------
# Value comparison helper
# ---------------------------------------------------------------------------

def _values_differ(val_a: Any, val_b: Any, field_type: str) -> bool:
    """Return True if two values are meaningfully different."""
    if val_a is None and val_b is None:
        return False
    if val_a is None or val_b is None:
        return True

    if field_type == "num":
        try:
            a, b = float(val_a), float(val_b)
            if a == 0 and b == 0:
                return False
            denom = max(abs(a), abs(b))
            return abs(a - b) / denom > NUMERIC_CONFLICT_TOLERANCE
        except (TypeError, ValueError):
            return str(val_a).strip() != str(val_b).strip()
    else:
        return str(val_a).strip().lower() != str(val_b).strip().lower()
