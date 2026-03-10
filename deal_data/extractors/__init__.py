"""
deal_data/extractors — per-source extraction modules.

Each extractor returns a list of raw candidate hits:
  {
    "field_key": str,
    "value": Any,
    "confidence": float,
    "raw_snippet": str,
    "source": "spreadsheet" | "om" | "email",
  }
"""
from __future__ import annotations
