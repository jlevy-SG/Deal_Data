from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any


# ---------------------------------------------------------------------------
# Per-field extraction result
# ---------------------------------------------------------------------------
@dataclass
class ExtractedField:
    """Holds the resolved value and full audit trail for a single deal field."""

    field_key: str          # e.g. "deal_name", "senior_loan_initial"
    label: str              # Human-readable label from mapping
    cell: str               # Target cell, e.g. "C7"
    value: Any              # Resolved value (str | float | int | None)
    source: str             # Winning source: "spreadsheet" | "om" | "email" | "none"
    confidence: float       # 0–1 confidence of the winning extraction
    raw_snippet: str = ""   # Text snippet the value was pulled from

    # Conflict tracking
    has_conflict: bool = False
    conflict_details: list[dict[str, Any]] = field(default_factory=list)
    # [{source: str, value: Any, confidence: float, raw_snippet: str}, ...]

    def as_dict(self) -> dict[str, Any]:
        return asdict(self)


# ---------------------------------------------------------------------------
# Full run request
# ---------------------------------------------------------------------------
@dataclass
class DealDataRequest:
    deal_id: str
    model_file_path: str                      # The .xlsm being sized (also used to auto-ID deal folder)
    mapping_file_path: str | None = None      # Defaults to templates/sumpage_mapping_v1.json
    deal_folder_path: str | None = None       # Override auto-discovery
    om_folder_path: str | None = None         # Override auto-discovery
    spreadsheet_paths: list[str] = field(default_factory=list)  # Additional spreadsheets to scan
    run_email: bool = True
    run_om: bool = True
    run_spreadsheet: bool = True
    email_folder_name: str = "Inbox"
    email_max_results: int = 10
    email_keywords: list[str] = field(default_factory=list)  # Extra words to match emails: address, lender, etc.
    overwrite_existing: bool = True           # Always overwrite cells; old values replaced
    openai_model: str | None = None           # Override; defaults to env or gpt-4o-mini
    use_ai_resolver: bool = True              # Use GPT-4o-mini to adjudicate candidates; falls back to rule-based
    run_id: str = ""
    results_file: str = ""                    # Path VBA provides; Python writes cell plan here

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "DealDataRequest":
        if not isinstance(data, dict):
            raise ValueError("Request must be a JSON object")
        deal_id = data.get("deal_id", "")
        model_file_path = data.get("model_file_path", "")
        if not deal_id:
            raise ValueError("deal_id is required")
        if not model_file_path:
            raise ValueError("model_file_path is required")
        return cls(
            deal_id=deal_id.strip(),
            model_file_path=model_file_path.strip(),
            mapping_file_path=data.get("mapping_file_path"),
            deal_folder_path=data.get("deal_folder_path"),
            om_folder_path=data.get("om_folder_path"),
            spreadsheet_paths=data.get("spreadsheet_paths", []),
            run_email=bool(data.get("run_email", True)),
            run_om=bool(data.get("run_om", True)),
            run_spreadsheet=bool(data.get("run_spreadsheet", True)),
            email_folder_name=data.get("email_folder_name", "Inbox"),
            email_max_results=int(data.get("email_max_results", 10)),
            email_keywords=[str(k) for k in data.get("email_keywords", [])],
            overwrite_existing=bool(data.get("overwrite_existing", True)),
            openai_model=data.get("openai_model"),
            use_ai_resolver=bool(data.get("use_ai_resolver", True)),
            run_id=data.get("run_id", ""),
            results_file=data.get("results_file", ""),
        )

    def as_dict(self) -> dict[str, Any]:
        return asdict(self)


# ---------------------------------------------------------------------------
# Full run result
# ---------------------------------------------------------------------------
@dataclass
class DealDataResult:
    run_id: str
    deal_id: str
    model_file_path: str
    status: str                                   # "success" | "partial" | "failed"
    fields: list[ExtractedField] = field(default_factory=list)
    conflicts: list[ExtractedField] = field(default_factory=list)  # Fields with has_conflict=True
    cells_written: list[str] = field(default_factory=list)
    cells_skipped: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    stage_timings: dict[str, float] = field(default_factory=dict)

    def as_dict(self) -> dict[str, Any]:
        d = asdict(self)
        return d

    @property
    def has_conflicts(self) -> bool:
        return len(self.conflicts) > 0
