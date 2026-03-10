from __future__ import annotations

import os
from pathlib import Path

# ---------------------------------------------------------------------------
# Source priority order (index 0 = highest priority)
# ---------------------------------------------------------------------------
SOURCE_PRIORITY: list[str] = ["spreadsheet", "om", "email"]

# ---------------------------------------------------------------------------
# Supported file extensions
# ---------------------------------------------------------------------------
SPREADSHEET_EXTENSIONS: frozenset[str] = frozenset({".xlsx", ".xls", ".xlsm", ".csv"})
PDF_EXTENSION: str = ".pdf"

# ---------------------------------------------------------------------------
# Default deal root (mirrors Greenlight's GL_DEALS_ROOT)
# ---------------------------------------------------------------------------
def default_deals_root() -> Path:
    env = os.getenv("DD_DEALS_ROOT", "").strip()
    if env:
        return Path(env)
    return Path(r"C:\Users\JonahLevy\Saluda Grade Advisory LLC\Saluda Grade CRE - Deals\Deals")


# ---------------------------------------------------------------------------
# Default relative paths within a deal folder
# ---------------------------------------------------------------------------
DEFAULT_OM_RELATIVE_PATH: str = "OM"
DEFAULT_SPREADSHEET_RELATIVE_PATHS: list[str] = [
    "Model",
    "Models",
    "Underwriting",
    "UW",
    "Financials",
    ".",
]

# ---------------------------------------------------------------------------
# Default mapping template
# ---------------------------------------------------------------------------
def default_mapping_path(base_dir: Path) -> Path:
    return base_dir / "templates" / "sumpage_mapping_v1.json"


# ---------------------------------------------------------------------------
# OpenAI defaults
# ---------------------------------------------------------------------------
OPENAI_DEFAULT_MODEL: str = "gpt-4.1-mini"
OPENAI_MAX_TOKENS_EXTRACTION: int = 1200

# ---------------------------------------------------------------------------
# Extraction confidence thresholds
# ---------------------------------------------------------------------------
REGEX_CONFIDENCE: float = 0.85
AI_CONFIDENCE: float = 0.70
SPREADSHEET_CONFIDENCE: float = 0.90

# ---------------------------------------------------------------------------
# Conflict: minimum value difference (relative) before flagging numeric fields
# ---------------------------------------------------------------------------
NUMERIC_CONFLICT_TOLERANCE: float = 0.01  # 1%
