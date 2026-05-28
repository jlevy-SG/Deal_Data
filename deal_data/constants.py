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
    # Walk up from this file to find the Deals folder automatically.
    # Expected layout: Deals/Z_Automations/Deal_Data/deal_data/constants.py
    here = Path(__file__).resolve()
    for parent in here.parents:
        if parent.name == "Deals" and (parent / "Z_Automations").is_dir():
            return parent
    raise RuntimeError(
        "Could not auto-detect the Deals root folder. "
        "Set the DD_DEALS_ROOT environment variable to the path of your Deals folder."
    )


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

# ---------------------------------------------------------------------------
# Known CRE brokerage firms (used to prevent misidentification as sponsor)
# ---------------------------------------------------------------------------
OWN_COMPANY_NAMES: list[str] = [
    "Saluda Grade", "Saluda Grade Advisory",
    "Hillcrest", "Hillcrest Capital", "Hillcrest Capital Partners",
]

# ---------------------------------------------------------------------------
# Known CRE brokerage firms (used to prevent misidentification as sponsor)
# ---------------------------------------------------------------------------
KNOWN_BROKERAGES: list[str] = [
    "JLL", "Jones Lang LaSalle",
    "CBRE",
    "Cushman & Wakefield", "Cushman Wakefield", "C&W",
    "BWE", "Bellwether Enterprise",
    "Eastdil Secured", "Eastdil",
    "Newmark", "NKF", "Newmark Knight Frank",
    "Marcus & Millichap",
    "Northmarq",
    "Walker & Dunlop",
    "Berkadia",
    "HFF",
    "Meridian Capital",
    "Colliers",
    "Avison Young",
    "Greystone",
    "Arbor",
    "Lument",
    "KeyBanc Capital Markets",
]
