from __future__ import annotations

"""
om_extractor.py — Extract deal facts from Offering Memorandum PDFs.

Strategy (in order):
  1. Extract full text from the PDF via pypdf.
  2. Run field-specific regex patterns over the text.
  3. For any field not resolved by regex, fall back to OpenAI structured
     extraction (if an API key is available).
"""

import os
import re
import json
from pathlib import Path
from typing import Any

from deal_data.io_utils import coerce_numeric, safe_str
from deal_data.constants import REGEX_CONFIDENCE, AI_CONFIDENCE

SOURCE = "om"

# ---------------------------------------------------------------------------
# Regex pattern library keyed by field_key
# ---------------------------------------------------------------------------

# Numeric dollar helpers
_DOLLAR = r"\$\s*[\d,]+(?:\.\d+)?\s*(?:million|mm|m|k|b)?"
_PCT = r"\d{1,3}(?:\.\d+)?\s*%"
_YEAR = r"(?:19|20)\d{2}"

_PATTERNS: dict[str, list[str]] = {
    # ---- Identity fields ----
    "address": [
        r"(?:address|located at|property address|site address)[:\s]+([0-9][^\n,]{5,80})",
        r"([0-9]{1,5}\s+[A-Z][a-zA-Z\s]+(?:Street|St|Avenue|Ave|Road|Rd|Boulevard|Blvd|Drive|Dr|Lane|Ln|Way|Court|Ct|Place|Pl|Highway|Hwy)[^\n]{0,40})",
    ],
    "city": [
        r"(?:city)[:\s]+([A-Za-z\s]{2,40})",
        r"(?:located in|situated in)\s+([A-Za-z\s]{2,30}),\s*[A-Z]{2}",
    ],
    "state": [
        r",\s*([A-Z]{2})\s+\d{5}",
        r"(?:state)[:\s]+([A-Z]{2}[a-z]*)(?:\b)",
    ],
    "zip": [
        r"\b(\d{5}(?:-\d{4})?)\b",
    ],
    "property_type": [
        r"(?:property type|asset type|product type)[:\s]+(multifamily|multi-family|apartment|office|retail|industrial|mixed.use|hotel|hospitality|self.storage|manufactured housing|student housing|seniors housing|medical office|life science)[^\n]{0,40}",
        r"\b(multifamily|multi-family|apartment|office|retail|industrial|mixed.use|hotel|self.storage)\s+(?:community|complex|property|building|portfolio)\b",
    ],
    "yr_built_reno": [
        r"(?:year built|yr built|vintage|built in|constructed in|renovated in|reno)[:\s]+(" + _YEAR + r"(?:\s*/\s*" + _YEAR + r")?)",
        r"(?:originally built|construction date)[:\s]+(" + _YEAR + r")",
    ],
    "loan_purpose": [
        r"(?:loan purpose|transaction type|purpose)[:\s]+(acquisition|refinance|refi|bridge|construction|value.add|lease.up|stabilized)[^\n]{0,30}",
        r"\b(acquisition|refinance|construction|bridge|value.add)\s+(?:loan|financing|bridge)\b",
        # Refinance-indicating phrases
        r"(repayment\s+of\s+(?:existing\s+)?(?:debt|mortgage|loan|indebtedness))",
        r"(retire\s+(?:existing\s+)?(?:debt|mortgage|loan))",
        r"(pay\s*(?:off|down)\s+(?:the\s+)?(?:existing\s+)?(?:debt|mortgage|loan))",
        r"(refinanc(?:e|ing)\s+(?:of\s+)?(?:the\s+)?(?:existing\s+)?(?:debt|mortgage|loan|property))",
        r"(debt\s+repayment|mortgage\s+repayment|loan\s+repayment)",
    ],
    "source": [
        r"(?:lender|capital source|originator|senior lender)[:\s]+([A-Za-z][^\n]{2,60})",
    ],
    "source_type": [
        r"(?:source type|lender type|capital type)[:\s]+([A-Za-z][^\n]{2,40})",
        r"\b(bank|credit union|life company|life co|cmbs|agency|fannie|freddie|hud|bridge fund|debt fund|mezz fund|private equity)\b",
    ],
    "sponsor": [
        r"(?:borrower|sponsor|guarantor|principal|developer)[:\s]+([A-Za-z][^\n]{3,60}(?:LLC|LP|Inc|Corp|Group|Capital|Properties|Investments)?)",
        r"(?:sponsored by|developed by)[:\s]+([A-Za-z][^\n]{3,60})",
    ],
    "loan_type": [
        r"(?:loan type|rate type|interest rate type)[:\s]+(fixed|floating|variable|adjustable|fixed.rate|floating.rate|variable.rate)",
        r"\b(fixed.rate|floating.rate|variable.rate|adjustable.rate)\s+(?:loan|mortgage|debt|financing)\b",
    ],
    "term_yr": [
        r"Term:\s+(\d+\s*\+\s*\d+(?:\s*\+\s*\d+)*)",   # "Term: 3 + 1 + 1"
        r"(?:loan term|maturity|term)[:\s]+(\d{1,3})\s*(?:-year|year|yr|years)",
        r"(\d{1,3})[- ]year\s+(?:loan|term|mortgage|bridge|construction)",
    ],
    "benchmark_index": [
        r"(?:benchmark|index|rate index|reference rate)[:\s]+([A-Za-z0-9\s\-\.]{2,30})",
        r"\b(1m sofr|30.day sofr|term sofr|1.month sofr|sofr|libor|prime rate|treasury|us treasury|t-bill|cmt)\b",
    ],
    # ---- Capital stack ----
    "senior_loan_initial": [
        # EXACT initial-draw patterns — must match BEFORE total/loan-amount patterns
        r"(?:initial funding|initial draw|initial advance|initial loan)[:\s]+(" + _DOLLAR + r")",
        r"Initial Funding[:\s]+(" + _DOLLAR + r")",
        # Senior-loan-specific initial patterns
        r"(?:senior loan|senior debt|first mortgage|1st mortgage|senior)[:\s]+(?:initial|commitment|proceeds|amount)[:\s]*(" + _DOLLAR + r")",
        r"(?:senior loan|senior)[:\s]+(" + _DOLLAR + r")",
        # DELIBERATELY excluded: "loan amount / total loan / loan size" — those are the total commitment,
        # NOT the initial draw.  Use the initial funding row instead.
    ],
    "mezzanine_initial": [
        r"(?:mezzanine|mezz|subordinate debt|sub debt)[:\s]+(?:initial|amount|commitment)?[:\s]*(" + _DOLLAR + r")",
    ],
    "junior_mezz_initial": [
        r"(?:junior mezz|junior mezzanine|preferred equity|pref equity)[:\s]+(?:initial|amount)?[:\s]*(" + _DOLLAR + r")",
    ],
    # ---- Capital stack futures ----
    "senior_loan_future": [
        # "Future Funding: $X" is the holdback portion of the senior loan
        r"(?:future funding|future draw|holdback|earnout)[:\s]+(" + _DOLLAR + r")",
    ],
    # ---- Transaction costs ----
    "purchase_initial": [
        # REQUIRE a colon after the label to avoid matching infographic
        # layouts where label and value appear on separate lines (e.g. 'Purchase Price\n$150k').
        r"(?:purchase price|acquisition price|sale price|contract price):\s*(" + _DOLLAR + r")",
        r"(?:asking price|list price|offering price):\s*(" + _DOLLAR + r")",
        # Narrative: 'purchasing the property for $X' — only match totals ($1M+)
        r"purchasing (?:the property|it) for (\$[\d,]+(?:\.\d+)?\s*(?:million|mm|m)?)",
        # Refinance: existing debt / loan payoff (used when loan_purpose is Refinance)
        r"(?:existing debt|existing loan|loan payoff|payoff amount|current balance|outstanding balance|existing mortgage|debt payoff|outstanding debt|current loan balance|current debt):\s*(" + _DOLLAR + r")",
    ],
    "capex_initial": [
        # NOTE: capex_initial regex is intentionally empty.
        # When a loan has a capex holdback (future funding), the amount appears
        # in both Uses-of-Funds and Sources-Future-Funding.  The main AI resolver
        # determines initial vs future from narrative context (see ai_resolver.py).
        # Adding a regex here would always return the TOTAL capex as initial, even
        # when the narrative says it is 'for future funding'.
    ],
    "capex_future": [
        # When capex is described as future funding / holdback
        r"capital expenditures[^\n]{0,80}(?:future funding|holdback|future draw)[^\n]{0,60}(" + _DOLLAR + r")",
        r"(?:future funding|holdback)[:\s]+(" + _DOLLAR + r")[^\n]{0,80}(?:capital|capex|renovation)",
    ],
    "closing_initial": [
        r"(?:closing costs|closing and financing|financing costs|loan fees|closing \& financing):\s*(" + _DOLLAR + r")",
    ],
    "sofr_cap_initial": [
        r"(?:sofr cap|rate cap|interest rate cap|cap premium|estimated rate cap)[:\s]+(" + _DOLLAR + r")",
    ],
}

# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def extract_from_oms(
    pdf_paths: list[Path],
    field_config: dict[str, dict],
    openai_model: str | None = None,
) -> list[dict[str, Any]]:
    """
    Run extraction over every OM PDF and return flat list of candidates.
    Regex is tried first; OpenAI called only for unresolved fields.
    """
    all_candidates: list[dict[str, Any]] = []

    for pdf_path in pdf_paths:
        text = _read_pdf_text(pdf_path)
        if not text.strip():
            continue

        regex_hits: dict[str, dict[str, Any]] = {}

        for field_key, cfg in field_config.items():
            field_type = cfg.get("type", "str")
            hit = _regex_extract(field_key, text, field_type)
            if hit is not None:
                regex_hits[field_key] = {
                    "field_key": field_key,
                    "value": hit["value"],
                    "confidence": REGEX_CONFIDENCE,
                    "raw_snippet": hit["snippet"],
                    "source": SOURCE,
                    "source_file": str(pdf_path),
                }

        all_candidates.extend(regex_hits.values())

        # AI fallback for fields not resolved by regex
        unresolved_keys = [
            fk for fk in field_config if fk not in regex_hits
        ]
        if unresolved_keys and _openai_available():
            ai_hits = _ai_extract(
                text=text,
                field_keys=unresolved_keys,
                field_config=field_config,
                model=openai_model or os.getenv("OPENAI_MODEL", "gpt-4.1-mini"),
                source_file=str(pdf_path),
            )
            all_candidates.extend(ai_hits)

    return all_candidates


# ---------------------------------------------------------------------------
# Regex extraction helpers
# ---------------------------------------------------------------------------

def _regex_extract(
    field_key: str, text: str, field_type: str
) -> dict[str, Any] | None:
    patterns = _PATTERNS.get(field_key, [])
    for pattern in patterns:
        try:
            match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
        except re.error:
            continue
        if not match:
            continue
        raw = match.group(1).strip()
        if not raw:
            continue
        if field_type == "num":
            coerced = coerce_numeric(raw)
            if coerced is None:
                continue
            return {"value": coerced, "snippet": match.group(0).strip()}
        else:
            value = raw
            # Normalize loan_purpose — map refinance-related phrases
            if field_key == "loan_purpose":
                v = value.lower()
                _REFI_INDICATORS = (
                    "repayment", "retire", "payoff", "pay off", "pay down",
                    "refinanc", "refi", "debt repayment", "mortgage repayment",
                    "loan repayment",
                )
                if any(ind in v for ind in _REFI_INDICATORS):
                    value = "Refinance"
            return {"value": value, "snippet": match.group(0).strip()}
    return None


# ---------------------------------------------------------------------------
# AI extraction fallback
# ---------------------------------------------------------------------------

def _openai_available() -> bool:
    key = os.getenv("OPENAI_API_KEY", "").strip()
    if not key or len(key) < 40 or not key.startswith("sk-"):
        return False
    low = key.lower()
    return not any(bad in low for bad in ("paste", "here", "placeholder", "example", "todo", "xxx"))


def _ai_extract(
    text: str,
    field_keys: list[str],
    field_config: dict[str, dict],
    model: str,
    source_file: str,
) -> list[dict[str, Any]]:
    """
    Call OpenAI to extract the specified fields from the OM text.
    Returns a list of candidate dicts.
    """
    try:
        from openai import OpenAI  # type: ignore
    except ImportError:
        return []

    # Build a concise field list for the prompt
    field_lines = []
    for fk in field_keys:
        cfg = field_config.get(fk, {})
        label = cfg.get("label", fk)
        ftype = cfg.get("type", "str")
        field_lines.append(f'  "{fk}": ("{label}", type={ftype})')

    # Truncate text to avoid token overflow (~10k chars covers most OMs)
    text_excerpt = text[:10_000]

    system_prompt = (
        "You are a commercial real estate data extraction assistant. "
        "Extract specific deal facts from the following Offering Memorandum text. "
        "Return ONLY a valid JSON object mapping each field key to its extracted value. "
        "If a value cannot be found, set it to null. "
        "For numeric fields return a plain number (no $, commas, or units). "
        "For string fields return a clean string.\n\n"
        "CRITICAL RULES:\n"
        "- loan_type: Bridge loans, construction loans, and value-add loans are FLOATING rate. "
        "Return 'Floating' unless the document EXPLICITLY states 'fixed rate' or 'fixed interest'. "
        "Presence of a rate cap, SOFR, or 'interest only' indicates a floating-rate loan.\n"
        "- senior_loan_initial: Return ONLY the INITIAL FUNDING / initial draw amount, NOT the total loan or max commitment. "
        "Look for 'Initial Funding: $X' in the Sources of Funds table.\n"
        "- purchase_initial: Return the TOTAL purchase price (e.g. $40,300,000), NOT a per-unit price. "
        "Look for 'Purchase Price: $X' in the Uses of Funds table. "
        "Ignore any 'per unit' or '/unit' figures.\n"
        "- capex_initial / capex_future: If the narrative says capex is 'included for future funding' or 'holdback', "
        "set capex_future to that amount and capex_initial to null.\n"
        "- yr_built_reno: Return as 'YYYY' or 'YYYY/YYYY' format only.\n"
        "- term_yr: Preserve extension format exactly (e.g. '3+1+1', '3 + 1 + 1'). Do NOT sum the numbers."
    )

    user_prompt = (
        f"Extract these fields from the OM text below:\n"
        + "\n".join(field_lines)
        + f"\n\nOM TEXT:\n{text_excerpt}\n\n"
        "Return ONLY the JSON object, no explanation."
    )

    try:
        client = OpenAI(api_key=os.getenv("OPENAI_API_KEY"))
        response = client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
            temperature=0.0,
            max_tokens=600,
            response_format={"type": "json_object"},
        )
        raw_json = response.choices[0].message.content or "{}"
        extracted: dict[str, Any] = json.loads(raw_json)
    except Exception:
        return []

    candidates: list[dict[str, Any]] = []
    for fk, val in extracted.items():
        if fk not in field_config or val is None:
            continue
        cfg = field_config[fk]
        field_type = cfg.get("type", "str")
        if field_type == "num":
            coerced = coerce_numeric(val)
            if coerced is None:
                continue
            final_val: Any = coerced
        else:
            final_val = safe_str(val)
            if not final_val:
                continue
        candidates.append({
            "field_key": fk,
            "value": final_val,
            "confidence": AI_CONFIDENCE,
            "raw_snippet": f"[AI] {fk}: {val}",
            "source": SOURCE,
            "source_file": source_file,
        })
    return candidates


# ---------------------------------------------------------------------------
# PDF text helper
# ---------------------------------------------------------------------------

def _read_pdf_text(path: Path, max_pages: int = 60) -> str:
    try:
        from pypdf import PdfReader  # type: ignore
    except ImportError:
        return ""
    try:
        reader = PdfReader(str(path))
        pages = []
        for i, page in enumerate(reader.pages):
            if i >= max_pages:
                break
            pages.append(page.extract_text() or "")
        return "\n".join(pages)
    except Exception:
        return ""
