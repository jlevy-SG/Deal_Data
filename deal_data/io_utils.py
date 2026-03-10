from __future__ import annotations

import json
from pathlib import Path
from typing import Any


def read_json(path: Path) -> Any:
    with path.open("r", encoding="utf-8-sig") as fh:  # utf-8-sig strips BOM if present
        return json.load(fh)


def write_json(path: Path, data: Any, indent: int = 2) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as fh:
        json.dump(data, fh, indent=indent, default=str)


def write_jsonl(path: Path, records: list[Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as fh:
        for record in records:
            fh.write(json.dumps(record, default=str) + "\n")


def safe_str(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def coerce_numeric(value: Any) -> float | None:
    """Try to parse a numeric value from various representations."""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip().replace(",", "").replace("$", "").replace("%", "")
    # Handle MM / M suffixes
    multiplier = 1.0
    if s.lower().endswith("mm"):
        multiplier = 1_000_000
        s = s[:-2].strip()
    elif s.lower().endswith("m") and not s.lower().endswith("mm"):
        multiplier = 1_000_000
        s = s[:-1].strip()
    elif s.lower().endswith("k"):
        multiplier = 1_000
        s = s[:-1].strip()
    elif s.lower().endswith("b"):
        multiplier = 1_000_000_000
        s = s[:-1].strip()
    try:
        return float(s) * multiplier
    except (ValueError, TypeError):
        return None
