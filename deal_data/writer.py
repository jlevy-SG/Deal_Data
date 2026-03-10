from __future__ import annotations

"""
writer.py – Build a cell-write plan JSON that VBA will apply directly.

Python never opens the .xlsm (avoids OneDrive/Excel file-lock issues).
VBA reads dd_results_*.json after Python exits, writes cells itself.

Each line of the results file is a compact JSON object:
  {"cell":"C7","value":"Atria at Crabtree Valley","source":"spreadsheet","conflict_comment":""}

VBA loops the lines, parses cell+value, writes to Sum. Pg, and adds
a cell comment for any entry that has a non-empty conflict_comment.
"""

import json
from pathlib import Path
from typing import Any

from deal_data.schemas import ExtractedField

# Rate fields are stored as spread percentages (e.g. 3.0 = 3.00%).
# Excel cells are percent-formatted, so we must write the decimal form (0.03)
# otherwise Excel displays the raw value multiplied by 100 (3 → 300%).
_PCT_FIELDS: frozenset[str] = frozenset({
    "senior_loan_rate",
    "mezzanine_rate",
    "junior_mezz_rate",
})


def build_cell_plan(
    model_path: Path,
    fields: list[ExtractedField],
    target_sheet: str,
    results_file: Path,
    overwrite_existing: bool = False,
) -> dict[str, Any]:
    """
    Write a one-JSON-object-per-line results file at results_file.
    Returns stats dict compatible with what pipeline.py expects:
      {cells_written, cells_skipped, conflicts_flagged, error}

    Note: model_path is accepted for API compatibility but not opened.
    VBA is the sole writer to the workbook.
    """
    result: dict[str, Any] = {
        "cells_written": [],
        "cells_skipped": [],
        "conflicts_flagged": [],
        "error": None,
    }

    lines: list[str] = []

    for field in fields:
        if field.value is None:
            result["cells_skipped"].append(
                f"{field.cell} ({field.field_key}): no value extracted"
            )
            continue

        # Build conflict comment (pipe-separated so VBA doesn't need to handle \n)
        conflict_comment = ""
        if field.has_conflict:
            parts = [f"[Deal_Data] Conflict — winner: {field.source}"]
            for cd in field.conflict_details:
                parts.append(
                    f"{cd['source']}: {cd['value']!r} (conf={cd.get('confidence', 0):.2f})"
                )
            conflict_comment = " | ".join(parts)
            result["conflicts_flagged"].append(f"{field.cell} ({field.field_key})")

        # Convert rate fields from percent (e.g. 3.0) to decimal (0.03) so
        # Excel's percentage-formatted cells display the correct value.
        write_value = field.value
        if field.field_key in _PCT_FIELDS:
            try:
                write_value = round(float(field.value) / 100, 6)
            except (TypeError, ValueError):
                pass  # non-numeric — leave as-is

        entry = {
            "cell": field.cell,
            "value": str(write_value),
            "source": field.source,
            "conflict_comment": conflict_comment,
        }
        lines.append(json.dumps(entry, ensure_ascii=False, separators=(",", ":")))
        result["cells_written"].append(
            f"{field.cell} ({field.field_key}) = {field.value!r} [{field.source}]"
        )

    try:
        results_file.parent.mkdir(parents=True, exist_ok=True)
        results_file.write_text("\n".join(lines), encoding="utf-8")
    except Exception as exc:
        result["error"] = f"Failed to write cell plan: {exc}"
        result["cells_written"] = []

    return result


# ---------------------------------------------------------------------------
# Legacy write_to_model kept for reference — not called by the pipeline
# ---------------------------------------------------------------------------

def write_to_model(
    model_path: Path,
    fields: list[ExtractedField],
    target_sheet: str,
    overwrite_existing: bool = False,
) -> dict[str, Any]:
    """DEPRECATED: direct openpyxl write causes permission errors on SharePoint-
    synced files. Use build_cell_plan() + VBA ApplyCellPlan instead."""
    return {
        "cells_written": [],
        "cells_skipped": [],
        "conflicts_flagged": [],
        "backup_path": "",
        "error": "write_to_model is deprecated; VBA writes cells via ApplyCellPlan.",
    }

