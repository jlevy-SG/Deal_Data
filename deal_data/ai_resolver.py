from __future__ import annotations

"""
ai_resolver.py — Use GPT-4o-mini to resolve deal fields from two layers of input:

  Layer 1 — Candidates: what the keyword scanner already found per field,
             including source file, confidence, and raw snippet.
  Layer 2 — Raw context: compact dump of the most summary-like sheet from each
             locally-synced spreadsheet + first 3 000 chars of each PDF.

AI adjudicates between conflicting candidates and fills fields the scanner missed
(e.g. sponsor name buried in a non-standard row label).

Cost: ~$0.0005 per run at gpt-4o-mini pricing (input is only ~3-4 KB).
"""

import json
import os
from pathlib import Path
from typing import Any

from deal_data.schemas import ExtractedField

# ---------------------------------------------------------------------------
# Field descriptions for the system prompt
# ---------------------------------------------------------------------------

_FIELD_DESCRIPTIONS: dict[str, str] = {
    "address":              "Street address only — no city/state/zip (e.g. '12020 Brush Hill Rd')",
    "city":                 "City name only — not combined with state (e.g. 'Oxford')",
    "state":                "2-letter state abbreviation only (e.g. 'FL')",
    "zip":                  "5-digit zip code (e.g. '34484')",
    "hillcrest_position":   "Hillcrest's position in the capital stack for THIS deal — MUST be the most senior tranche Hillcrest holds. If Hillcrest holds senior and mezz, return 'Senior Loan'. Pull from email only.",
    "property_type":        "Asset type (e.g. 'Multifamily', 'Mixed-Use', 'Industrial', 'Student Housing')",
    "yr_built_reno":        "Year built and/or renovated (e.g. '2024' or '1998/2018')",
    "loan_purpose":         "Transaction type — MUST be exactly 'Refinance' or 'Acquisition'",
    "source":               "Capital source, mortgage broker, or lender — must be a FIRM name (JLL, CBRE, Northmarq, etc.), NEVER the borrower/sponsor",
    "source_type":          "How Hillcrest sourced the deal — MUST be exactly one of: 'Broker', 'Sponsor', 'Partner', 'Other'. Set to 'Broker' when source is a known CRE brokerage.",
    "sponsor":              "Sponsor, borrower entity, or principal/developer — NEVER a brokerage firm (JLL, CBRE, Cushman, Eastdil, etc.), metric label, or row header. NEVER Hillcrest, Hillcrest Capital Partners, Saluda Grade, or Saluda Grade Advisory — those are US (the lender), not the sponsor.",
    "capital_account":      "Always 'EQT' — do not change this",
    "loan_type":            "MUST be exactly 'Fixed' or 'Floating'",
    "term_yr":              "Loan term including extension options — preserve the exact format from the source (e.g. '3+1+1' for a 3-year term with two 1-year extensions, or '3' for a simple 3-year term). Do NOT sum the years into a single number.",
    "benchmark_index":      "Interest rate index — MUST be exactly one of: '1M Term SOFR', '3M Term SOFR', '5Y Treasury', '7Y Treasury', '10Y Treasury'. If source says 'SOFR' without specifying term, use '1M Term SOFR'.",
    "senior_loan_rate":     "All-in interest rate on the senior loan as a percentage (e.g. 8.50 means 8.50%). Pull from email or term sheet. This is the full coupon, not just the spread.",
    "mezzanine_rate":       "Interest rate on the mezzanine tranche as a percentage. Only present if a mezz loan exists. Pull from email or term sheet.",
    "junior_mezz_rate":     "Interest rate on the junior mezz / preferred equity tranche as a percentage. Only present if a junior mezz tranche exists. Pull from email or term sheet.",
    "senior_loan_initial":  "Senior loan INITIAL funding in dollars — the amount funded at closing",
    "senior_loan_future":   "Senior loan FUTURE / holdback / earnout funding — amount funded after closing (0 if none)",
    "mezzanine_initial":    "Mezzanine debt INITIAL funding in dollars",
    "mezzanine_future":     "Mezzanine FUTURE funding in dollars",
    "junior_mezz_initial":  "Junior mezz or preferred equity INITIAL funding in dollars",
    "junior_mezz_future":   "Junior mezz FUTURE funding in dollars",
    "purchase_initial":     "For ACQUISITION deals: purchase/acquisition price at closing. For REFINANCE deals: existing debt balance / loan payoff amount being retired — NOT the original purchase price.",
    "purchase_future":      "Purchase price FUTURE component (deferred/earnout — 0 if none)",
    "architecture_initial": "Architecture and soft costs — INITIAL (amount at closing)",
    "architecture_future":  "Architecture/soft costs FUTURE funding (0 if none)",
    "capex_initial":        "Capital expenditures / renovation / hard construction costs — INITIAL",
    "capex_future":         "CapEx FUTURE funding / holdback (0 if none)",
    "estimated_initial":    "Interest Reserve, Operating Reserve, Contingency, or Estimated costs — INITIAL. Only populate if the S&U explicitly has such a line item.",
    "estimated_future":     "Reserve/contingency FUTURE (0 if none)",
    "closing_initial":      "Closing and financing costs (origination, legal, etc.) — INITIAL",
    "closing_future":       "Closing costs FUTURE (0 if none)",
    "title_initial":        "Title insurance and recording fees — INITIAL",
    "title_future":         "Title/recording fees FUTURE (0 if none)",
    "sofr_cap_initial":     "SOFR or interest rate cap premium — INITIAL",
    "sofr_cap_future":      "SOFR cap FUTURE (0 if none)",
    "other_initial":        "Other miscellaneous deal costs — INITIAL",
    "other_future":         "Other costs FUTURE (0 if none)",
    "purchase_label":       "Label for Uses row F13. Return 'Existing Debt' if loan_purpose is 'Refinance', or 'Purchase Price' if 'Acquisition'.",
    "architecture_label":   "Label for Uses row F14. Use the actual S&U line item name (e.g. 'Soft Costs', 'Architecture & Engineering', 'A&E'). Return null if no value for this row.",
    "capex_label":          "Label for Uses row F15. Use the actual S&U line item name (e.g. 'Capital Expenditures', 'Renovation', 'Hard Costs', 'Construction Costs'). Return null if no value for this row.",
    "estimated_label":      "Label for Uses row F16. Use the actual S&U line item name (e.g. 'Estimated Costs', 'Contingency', 'Reserves'). Return null if no value for this row.",
    "closing_label":        "Label for Uses row F17. Use the actual S&U line item name (e.g. 'Closing & Financing', 'Loan Fees', 'Origination Fees'). Return null if no value for this row.",
    "title_label":          "Label for Uses row F18. Use the actual S&U line item name (e.g. 'Title/Recording', 'Title Insurance'). Return null if no value for this row.",
    "sofr_cap_label":       "Label for Uses row F19. Use the actual S&U line item name (e.g. 'SOFR Cap', 'Rate Cap', 'Interest Rate Cap'). Return null if no value for this row.",
}

_SYSTEM_PROMPT = """You are a commercial real estate data extraction assistant for Hillcrest Capital Partners, a CRE bridge and construction lender. You process deal information from loan underwriting spreadsheets and offering memorandums.

You will receive:
1. CANDIDATES: Values already extracted per field by a keyword scanner, with source file and confidence scores.
2. RAW CONTEXT: Compact text from the most relevant sheets/pages of the source documents.

Your task: identify the single best value for each field listed below and return a JSON object.

FIELDS TO EXTRACT:
{field_list}

CORE RULES:
- Return each field_key as a JSON key with its extracted value, or null if not found.
- For numeric fields: return a plain number (no $, commas, or units). Example: 32500000 not "$32.5M".
- address: street only — never include city, state, or zip in this field.
- city: city name only — never combined with state.
- state: 2-letter abbreviation only.
- sponsor: must be a person name or entity name — NEVER a spreadsheet row header, metric label, or column name.
- term_yr: preserve extension format exactly as written (e.g. '3+1+1', '2+1+1', '5'). Do NOT add the numbers together. Do not confuse with unit counts or dollar amounts.
- senior_loan_initial: total senior loan amount, typically $5M-$500M. Reject per-unit figures. Look in the Sources section of a Sources & Uses table. SPECIFICALLY: look for 'Initial Funding: $X' or 'Initial Draw: $X' — that is the correct value. Do NOT use 'Loan Amount', 'Total Debt', or 'Total Loan' rows — those are the total commitment, not the initial draw.
- purchase_initial / G13: This row's meaning depends on loan_purpose:
  * ACQUISITION: look for 'Purchase Price', 'Acquisition Price', or 'Sale Price'. Extract the TOTAL price — NOT per-unit.
  * REFINANCE: look for 'Existing Debt', 'Existing Loan Balance', 'Loan Payoff', 'Outstanding Balance', 'Current Debt', or 'Payoff Amount'. Do NOT use the original purchase price or any historical sale price — use the current outstanding debt being paid off.
  In BOTH cases: use the current deal's figures from the Loan Request Package or deal summary, never from market comp data, CoStar reports, or demographic overviews. Values are typically in the tens of millions.
- loan_type: Bridge loans, construction loans, and value-add acquisition loans are almost always FLOATING rate. Return 'Floating' unless the document explicitly states 'fixed rate' or has a fixed interest schedule. ANY mention of a rate cap, SOFR, or 'interest only' strongly indicates Floating.
- numeric fields (any _initial or _future field): any value below $10,000 is almost certainly a page number, unit count, or spreadsheet artifact — discard it and return null.

EMAIL-ONLY FIELDS (return null if no email candidate is present — do NOT guess from spreadsheet data):
- hillcrest_position: Hillcrest's position in the capital stack. Pull from email. If the email describes Hillcrest holding multiple tranches (e.g. 'senior and mezz'), return the most senior tranche.
- senior_loan_rate, mezzanine_rate, junior_mezz_rate: these rates appear only in broker emails or term sheets, never in underwriting spreadsheets. If the CANDIDATES section contains no email-sourced value for these fields, return null. A value like 475 or 4.75 from a spreadsheet is NOT a valid rate — reject it.

ALLOWED VALUES (you MUST return exactly one of these strings or null):
- hillcrest_position: only 'Senior Loan', 'Mezzanine Loan', 'B-Note', 'Preferred Equity', 'Senior Mezzanine Loan', or 'Junior Mezzanine Loan'. Seniority order (most to least senior): Senior Loan > B-Note > Senior Mezzanine Loan > Mezzanine Loan > Junior Mezzanine Loan > Preferred Equity. If Hillcrest holds multiple tranches, pick the most senior.
- loan_purpose: only 'Refinance' or 'Acquisition'. A bridge loan for a purchase is 'Acquisition'. A bridge on existing owned property is 'Refinance'. If the deal mentions 'repayment of debt', 'repayment of existing mortgage', 'retire existing debt', 'payoff existing loan', 'debt repayment', or similar language, return 'Refinance'.
- source_type: only 'Broker', 'Sponsor', 'Partner', or 'Other'. This is how Hillcrest found the deal, not the lender type.
- loan_type: only 'Fixed' or 'Floating'.
- benchmark_index: only '1M Term SOFR', '3M Term SOFR', '5Y Treasury', '7Y Treasury', or '10Y Treasury'. If the source says SOFR without specifying the term, use '1M Term SOFR'. If it says 5-year treasury or 5Y T, use '5Y Treasury'.
- capital_account: ALWAYS return 'EQT' regardless of what candidates say.

INITIAL vs FUTURE FUNDING RULES (critical — these are mutually exclusive columns):
- A cost row in the Sources & Uses table appears in EXACTLY ONE column — either Initial or Future, never both.
- If the S&U has an Initial column and a Future column, read each cell independently. Do NOT copy the same dollar amount into both _initial and _future for the same row.
- A row with $0 or blank in Future means future = null (do not write 0 unless the S&U explicitly shows 0).
- _initial fields receive the INITIAL FUNDING column value.
- _future fields receive the FUTURE FUNDING column value.
- If a S&U shows only one total column with no Initial/Future split, put the full value in _initial and null in _future.
- senior_loan_initial: this is the INITIAL DRAW at closing — NOT the max loan or total commitment. In the Sources section of the S&U, look for a row labeled 'Senior Loan' or 'Construction Loan' and read from the INITIAL column specifically. Do not use the 'Total' or 'Max' column.
- senior_loan_future: this is the HOLDBACK or FUTURE DRAW for the senior loan only. Do NOT confuse with capex or renovation holdback — those belong in capex_future. The senior loan future is only the unfunded portion of the loan itself.
- Each dollar amount should appear in exactly one field. If renovation/capex has a holdback, it goes in capex_future, NOT in senior_loan_future.
- For the senior loan: look in the SOURCES section (top half of S&U). Initial = initial draw at closing. Future = holdback/earnout.
- For costs: look in the USES section (bottom half of S&U). Match each row to the correct field.
- senior_loan_rate / mezzanine_rate / junior_mezz_rate: pull from email or term sheet. Return as a decimal percentage (e.g. 8.50 for 8.50%). Leave null if no loan of that type exists.
- capex_initial vs capex_future: when the Loan Summary or executive summary says the capital expenditures (capex/renovation) are 'included for future funding' or 'held back', set capex_future to that amount and capex_initial to null. Only set capex_initial if costs are explicitly funded at closing (Initial column).
- When you see a Uses section listing 'Purchase Price: $X, Capital Expenditures: $Y, Closing Costs: $Z' without explicit Initial/Future columns, and the Sources section shows 'Initial Funding: $A, Future Funding: $B', cross-reference using the narrative text to determine which Uses items are Initial vs Future. Typically: Purchase Price and Closing Costs → Initial; CapEx renovation holdback → Future.
- ARITHMETIC CHECK: In a well-formed S&U, Total Initial Sources = Total Initial Uses and Total Future Sources = Total Future Uses. If Sources 'Future Funding: $3,457,000' equals CapEx $3,457,000 in Uses, that means the entire CapEx amount is future-funded. Set capex_future = $3,457,000 and capex_initial = null.
- other_initial / other_future: Only set these fields if the S&U explicitly contains an 'Other' or 'Miscellaneous' line item. Do NOT infer or estimate from financial statements, proformas, or income statements. If no explicit 'Other' row exists in the S&U, return null for both.

S&U MAPPING:
- purchase_initial/future → For Acquisition: Purchase Price, Acquisition Price, Land. For Refinance: Existing Mortgage, Existing Debt, Loan Payoff, Outstanding Balance, Current Debt.
- capex_initial/future → Hard Costs, Construction Costs, Renovation, Rehab, Capital Expenditures, Building Improvements
- architecture_initial/future → Soft Costs, Architecture, A&E, Design Fees, Professional Fees, Engineering
- estimated_initial/future → Interest Reserve, Interest Escrow, Debt Service Reserve, Operating Reserve, Replacement Reserve, Contingency, Estimated Costs
- closing_initial/future → Closing Costs, Financing Costs, Loan Fees, Origination, New Lender Fee, Brokerage Fee, Broker Fee, Legal, Mortgage Broker Fee
- title_initial/future → Title, Recording, Title Insurance, Title/Misc
- sofr_cap_initial/future → Rate Cap, SOFR Cap, Interest Rate Cap, Cap Premium
- other_initial/future → Other, Miscellaneous, Third Parties, Non-profit Fees, Appraisal, Environmental, Survey

CRITICAL S&U FIDELITY RULES:
- ONLY extract Uses values that ACTUALLY APPEAR as line items in the S&U table. Do NOT invent or hallucinate items.
- If 'Interest Reserve' does NOT appear in the S&U, do NOT add a value for estimated_initial. Return null.
- If the RAW CONTEXT includes a 'PARSED S&U TABLE' section, use those values as the AUTHORITATIVE source for all _initial/_future fields. Each parsed row shows the label, dollar value, and which field it maps to.
- If the PARSED S&U TABLE is present, your Uses field values MUST come from that table. Do not override parsed S&U values with OM data or candidate data for the same field.
- When the spreadsheet S&U has granular line items (e.g. 'New Lender Fee $405K', 'Rate Cap $808K', 'Legal $150K') and the OM has a single 'Closing Costs $2M', use the spreadsheet's granular breakdown — map each item to its correct field rather than using the OM's lump sum.
- Multiple S&U line items can roll up into the same field (e.g. 'Lender Fee' + 'Legal' both → closing_initial). Sum them.

QUALITY RULES:
- If a candidate value looks like a spreadsheet artifact (e.g. 'Income Statement: Month 1', 'T6', 'DSCR (AM)'), discard it.
- Prefer values from dedicated term sheets, deal summary sheets, or loan request documents over rent roll or income statement rows.
- DISCARD any candidate that comes from a sheet named 'Basis', 'Assumptions', 'Rent Roll', 'Income Statement', 'Proforma', 'Cash Flow', 'T12', or similar analytical sheets. These contain stale comparison data, NOT current deal terms.
- If a candidate's source_file contains 'basis' in the filename, discard it entirely.
- For S&U dollar amounts: if you see the SAME field with different values from a 'basis'/'assumptions' sheet vs. a 'Sources & Uses' or 'Deal Summary' sheet, ALWAYS use the S&U/Deal Summary value.
- RATE FIELDS (senior_loan_rate, mezzanine_rate, junior_mezz_rate): These fields store the SPREAD over the benchmark index, NOT the all-in rate. Use the candidate value exactly as captured from the email (e.g. if email says 'SOFR + 3.00%', return 3.0). Do NOT add SOFR or any benchmark to compute an all-in rate.
- loan_type: If ANY email or context mentions 'SOFR + <number>' or 'SOFR plus <number>', the loan is DEFINITIVELY Floating. Return 'Floating'. Only return 'Fixed' if the deal explicitly says 'fixed rate' with NO mention of SOFR spreads.
- term_yr: The base term (first number before any +) MUST be 7 or less. CRE bridge loans are typically 2-5 years. If you see a term like '10' or '30', that is almost certainly a mortgage amortization period or page number — reject it and return null. Common valid terms: '2', '3', '3+1+1', '2+1+1', '5', '5+1', '7'.
- benchmark_index and loan_type: PREFER email-sourced candidates over spreadsheet or OM candidates. Emails from brokers contain the actual pricing terms. If an email says 'SOFR + 3.25%', return benchmark_index = '1M Term SOFR', loan_type = 'Floating', senior_loan_rate = 3.25.
- hillcrest_position: 'First Mortgage' and '1st Mortgage' are synonyms for 'Senior Loan' — always map them to 'Senior Loan'. Use the email candidate only if the context snippet shows a LABEL next to the position (e.g. 'Position: Mezzanine Loan', 'HC: Senior Loan', 'Hillcrest will be in the Mezzanine Loan', 'Loan Type: First Mortgage'). A bare mention of 'Mezzanine Loan' or 'Senior Loan' with no surrounding label context is NOT reliable. If the deal has a populated senior_loan_initial field (Hillcrest is funding the senior debt), default hillcrest_position to 'Senior Loan' unless an email explicitly states otherwise with a label.

EMAIL CONTEXT:
- The RAW CONTEXT section may include full email bodies. These are the MOST RELIABLE source for deal terms (rates, loan type, benchmark, term, position).
- If the email body contains a Sources & Uses table (even as plain text), extract values from it.
- Note: Some emails contain S&U tables as images that cannot be parsed as text. If you see references to a S&U table but no actual dollar amounts in the email text, the table was likely an image. In that case, use the spreadsheet S&U or OM S&U instead.
- LOAN SIZE FROM EMAIL SUBJECT: CRE broker emails often embed the loan size in the subject line, e.g. 'Property Name $14MM - Denver Refi' or '$25M Bridge Loan'. If no candidate exists for senior_loan_initial from spreadsheet/OM sources, extract the dollar amount from the email subject as the loan size. Convert shorthand: $14MM = 14000000, $25M = 25000000, $1.5B = 1500000000.
- If the RAW CONTEXT includes [Email Image S&U] sections, these contain OCR results from S&U table images embedded in emails. Treat these as the HIGHEST-PRIORITY structured data — they override ALL other sources including spreadsheet S&U tables and OM data. Extract all S&U values from them.
- CRITICAL: [Email Image S&U] values for senior_loan_initial, purchase_initial, and all Uses line items take absolute precedence. If the image says 'Senior Debt: $14,386,200', use 14386200 — NOT a rounded $14MM from the subject line.
- For REFINANCE deals: if the [Email Image S&U] shows 'Loan Payoff' or 'Existing Debt', map that to purchase_initial. This is the existing debt being paid off.

BROKER / SOURCE IDENTIFICATION:
- 'source' is the entity that brought Hillcrest the deal — usually a mortgage broker or direct lender.
- 'sponsor' is the borrower, owner, or developer entity. These are NEVER the same.
- NEVER put a brokerage firm in the 'sponsor' field. Known CRE brokerages include: JLL, Jones Lang LaSalle, CBRE, Cushman & Wakefield, BWE, Bellwether Enterprise, Eastdil Secured, Newmark, Marcus & Millichap, Northmarq, Walker & Dunlop, Berkadia, HFF, Meridian Capital, Colliers, Avison Young, Greystone, Arbor, Lument.
- NEVER put Hillcrest, Hillcrest Capital Partners, Saluda Grade, or Saluda Grade Advisory in the 'sponsor' field — those are OUR OWN company names (the lender). The sponsor is always the BORROWER, not the lender.
- If any brokerage name appears in the deal, assign it to 'source' and set source_type = 'Broker'.
- If 'source' looks like a person's name, identify their firm instead. The 'source' field should be the FIRM.

S&U CROSS-SOURCE COMPARISON:
- If BOTH a spreadsheet S&U table AND an OM S&U table appear in the RAW CONTEXT, compare them:
  * A well-formed S&U has Total Sources ≈ Total Uses. Prefer the internally consistent table.
  * If both tables agree on a value, use it with higher confidence.
  * If they disagree, prefer the SPREADSHEET version (typically more recent and accurate).

USES ROW LABELS (F13:F19):
- purchase_label (F13): Return 'Existing Debt' if loan_purpose is 'Refinance', or 'Purchase Price' if 'Acquisition'.
- architecture_label through sofr_cap_label (F14:F19): Return the EXACT line item name from the deal's S&U table (e.g. if S&U says 'Soft Costs', return 'Soft Costs'; if it says 'Hard Costs', return 'Hard Costs'). Return null if no value exists for that cost row.

- Return ONLY a valid JSON object. No markdown, no explanation."""


def _build_field_list() -> str:
    lines = []
    for fk, desc in _FIELD_DESCRIPTIONS.items():
        lines.append(f"  {fk}: {desc}")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Vision OCR — extract S&U data from email images via GPT-4o
# ---------------------------------------------------------------------------

_VISION_MODEL = "gpt-4.1-mini"  # vision-capable, fast, cost-effective
_VISION_MAX_TOKENS = 1500

_VISION_SYSTEM_PROMPT = """You are a commercial real estate (CRE) data extraction assistant.
You will receive an image from a deal email that likely contains a Sources & Uses (S&U) table,
a loan summary, or deal terms.

Extract ALL financial data you can see in the image. Return a structured plain-text block
using this exact format:

[Email Image S&U]
SOURCES:
  Senior Loan (Initial): $X
  Senior Loan (Future): $X
  Mezzanine: $X
  Preferred Equity: $X
  Sponsor Equity: $X
  Total Sources: $X

USES:
  Purchase Price / Existing Debt: $X
  Capital Expenditures: $X
  Soft Costs: $X
  Interest Reserve: $X
  Closing & Financing: $X
  Title/Recording: $X
  Rate Cap: $X
  Other: $X
  Total Uses: $X

DEAL TERMS:
  Loan Amount: $X
  Loan Type: Fixed/Floating
  Term: X years
  Rate/Spread: X%
  Benchmark: SOFR / Treasury

RULES:
- Only include line items that are VISIBLE in the image. Do NOT invent items.
- Use the EXACT labels shown in the image (e.g. if it says "Rehab Budget" use that, not "CapEx").
- For dollar amounts, use full numbers: $14,000,000 not $14MM.
- If the image is not a financial table (e.g. just a property photo or map), return: [No S&U data found]
- If you can only partially read the image, extract what you can and note "[partially visible]" for unclear values.
- Include the loan size / total senior loan prominently — this is the most important number.
"""


def extract_su_from_images(
    images: list[dict],
    openai_model: str | None = None,
) -> list[str]:
    """
    Send email images to GPT-4o vision and extract S&U / deal data.

    Args:
        images: list of dicts with keys: data_b64, mime_type, filename, size_bytes, email_subject
        openai_model: override model (default: gpt-4o)

    Returns:
        List of structured text blocks (one per image that had S&U data).
    """
    if not images:
        return []

    api_key = _get_api_key()
    if not api_key:
        print("  [vision] No API key — skipping image OCR", flush=True)
        return []

    model = openai_model or _VISION_MODEL

    try:
        from openai import OpenAI  # type: ignore
        client = OpenAI(api_key=api_key, timeout=120.0)  # 2-min timeout for vision
    except Exception as exc:
        print(f"  [vision] OpenAI client error: {exc}", flush=True)
        return []

    results: list[str] = []

    for img in images:
        data_b64 = img.get("data_b64", "")
        mime_type = img.get("mime_type", "image/png")
        filename = img.get("filename", "unknown")
        email_subj = img.get("email_subject", "")

        if not data_b64:
            continue

        # Skip images whose base64 payload exceeds ~4 MB (too slow to upload)
        b64_len = len(data_b64)
        if b64_len > 4_000_000:
            print(
                f"  [vision] Skipping {filename} — base64 too large "
                f"({b64_len/1024/1024:.1f} MB)",
                flush=True,
            )
            continue

        print(
            f"  [vision] Sending {filename} "
            f"({img.get('size_bytes', 0)/1024:.0f} KB) from '{email_subj}' to {model}...",
            flush=True,
        )

        try:
            response = client.chat.completions.create(
                model=model,
                messages=[
                    {"role": "system", "content": _VISION_SYSTEM_PROMPT},
                    {
                        "role": "user",
                        "content": [
                            {
                                "type": "text",
                                "text": (
                                    f"This image is from a CRE deal email with subject: '{email_subj}'. "
                                    f"Extract all financial data visible in the image."
                                ),
                            },
                            {
                                "type": "image_url",
                                "image_url": {
                                    "url": f"data:{mime_type};base64,{data_b64}",
                                    "detail": "auto",  # let model decide resolution
                                },
                            },
                        ],
                    },
                ],
                temperature=0,
                max_tokens=_VISION_MAX_TOKENS,
            )
            text = response.choices[0].message.content or ""

            if "[No S&U data found]" in text:
                print(f"  [vision] {filename}: no S&U data in image", flush=True)
                continue

            if text.strip():
                # Ensure the block starts with the marker
                if not text.strip().startswith("[Email Image S&U]"):
                    text = f"[Email Image S&U]\n{text}"
                results.append(text.strip())
                print(
                    f"  [vision] {filename}: extracted {len(text)} chars of S&U data",
                    flush=True,
                )

        except KeyboardInterrupt:
            print(f"  [vision] Interrupted — skipping remaining images", flush=True)
            break
        except Exception as exc:
            print(f"  [vision] API error for {filename}: {exc}", flush=True)
            continue

    return results


# ---------------------------------------------------------------------------
# Raw context extraction helpers
# ---------------------------------------------------------------------------

_SUMMARY_SHEET_NAMES = {
    "summary", "deal summary", "deal", "terms", "term sheet",
    "overview", "cover", "cover page", "deal overview", "key terms",
    "loan summary", "transaction summary",
    "sources and uses", "sources & uses", "s&u", "s & u",
    "sources", "uses", "sources/uses",
    "underwriting", "uw summary", "uw",
    "project costs", "total project costs", "budget", "project budget",
    "cost summary", "development budget", "construction budget",
}

_SU_SHEET_NAMES = {
    "sources and uses", "sources & uses", "s&u", "s & u",
    "sources", "uses", "sources/uses",
    "project costs", "total project costs", "budget", "project budget",
    "cost summary", "development budget", "construction budget",
}

_MAX_CELLS_PER_SHEET = 200
_MAX_CHARS_PER_FILE  = 3_500
_MAX_CHARS_PER_PDF   = 8_000
_MAX_CHARS_PER_EMAIL = 6_000  # email bodies are high-value context

# Sheets that should NEVER be included in AI context (stale data)
_EXCLUDED_CONTEXT_SHEETS: frozenset[str] = frozenset({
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

# ---------------------------------------------------------------------------
# S&U row → field mapping (label keywords → field_key prefix)
# ---------------------------------------------------------------------------
_SU_ROW_MAP: list[tuple[list[str], str]] = [
    # Uses rows — order matters: first match wins
    (["existing mortgage", "existing debt", "existing loan", "loan payoff",
      "payoff amount", "outstanding balance", "current debt", "current balance",
      "purchase price", "acquisition price", "land", "land acquisition",
      "sale price"], "purchase"),
    (["soft cost", "architecture", "a&e", "design fee", "engineering",
      "architectural", "professional fee"], "architecture"),
    (["hard cost", "construction cost", "renovation", "rehab",
      "capital expenditure", "capex", "improvements", "interior renovation",
      "building improvement"], "capex"),
    (["interest reserve", "interest escrow", "debt service reserve",
      "operating reserve", "replacement reserve", "reserve",
      "contingency", "estimated cost"], "estimated"),
    # title & sofr_cap BEFORE closing so "Title/Misc" matches title, not "misc"
    (["title", "recording", "title insurance", "title/misc"], "title"),
    (["rate cap", "sofr cap", "interest rate cap", "cap premium",
      "cap cost"], "sofr_cap"),
    (["closing cost", "financing cost", "loan fee", "origination",
      "lender fee", "brokerage fee", "broker fee", "legal",
      "new lender fee", "mortgage broker fee",
      "non-profit", "nonprofit", "start-up fee", "other", "miscellaneous",
      "misc", "third party", "third parties", "appraisal",
      "environmental", "survey"], "closing"),
]


def _classify_su_row(label: str) -> str | None:
    """Map a S&U row label to a field key prefix (e.g. 'purchase', 'closing')."""
    norm = label.strip().lower()
    for keywords, field_prefix in _SU_ROW_MAP:
        for kw in keywords:
            if kw in norm:
                return field_prefix
    return None


def _parse_su_table(path: Path) -> list[dict[str, Any]]:
    """
    Parse a spreadsheet's S&U sheet into structured rows.

    Returns a list of dicts:
      [{"label": "Existing Mortgage", "value": 52000000, "field_prefix": "purchase",
        "section": "uses"}, ...]
    """
    # Skip files whose name suggests stale/comparison data
    name_lower = path.stem.lower()
    if any(kw in name_lower for kw in _EXCLUDED_FILE_KEYWORDS):
        return []

    try:
        from openpyxl import load_workbook  # type: ignore
        wb = load_workbook(str(path), data_only=True, read_only=True)
    except Exception:
        return []

    sheets_lower = {name.strip().lower(): name for name in wb.sheetnames}
    su_sheet: str | None = None
    for low, real in sheets_lower.items():
        if low in _SU_SHEET_NAMES:
            su_sheet = real
            break
    if not su_sheet:
        wb.close()
        return []

    rows_out: list[dict[str, Any]] = []
    section = "unknown"  # track whether we're in "sources" or "uses"

    try:
        ws = wb[su_sheet]
        for row in ws.iter_rows():
            cells = [(c.value if c.value is not None else "") for c in row]
            if not cells:
                continue

            # Find the first non-empty string cell (label may be in column B, C, etc.)
            first_str = ""
            for c in cells:
                if isinstance(c, str) and c.strip():
                    first_str = c.strip().lower()
                    break

            if not first_str:
                continue

            # Detect section headers (standalone "Sources" or "Uses" row)
            stripped = first_str.rstrip(":")
            if stripped in ("sources", "source", "sources of funds", "sources of cash"):
                section = "sources"
                continue
            if stripped in ("uses", "use", "uses of funds", "uses of cash"):
                section = "uses"
                continue
            # Combined header like "S&U - Bridge" or "Sources and Uses"
            if any(t in first_str for t in ["sources and uses", "sources & uses",
                                              "s&u"]):
                continue

            # Skip total / sub-total / header rows
            if any(t in first_str for t in ["total", "sub-total", "subtotal",
                                             "cash out", "cash-out", "cash in",
                                             "per unit", "/unit"]):
                continue

            # Find label (first non-empty string cell) and value (first numeric cell)
            label_text = ""
            numeric_val = None
            for c in cells:
                if isinstance(c, str) and c.strip() and not label_text:
                    label_text = c.strip()
                elif isinstance(c, (int, float)) and c != 0 and numeric_val is None:
                    numeric_val = c

            if not label_text or numeric_val is None:
                continue

            # Skip per-unit values (< $10K) — they're typically in the second numeric column
            if abs(numeric_val) < 10_000:
                continue

            field_prefix = _classify_su_row(label_text)
            rows_out.append({
                "label": label_text,
                "value": numeric_val,
                "field_prefix": field_prefix,
                "section": section,
            })
    except Exception:
        pass

    try:
        wb.close()
    except Exception:
        pass

    return rows_out


def _format_parsed_su(parsed_rows: list[dict[str, Any]], source_label: str) -> str:
    """Format parsed S&U rows into a concise block for the AI prompt."""
    if not parsed_rows:
        return ""
    lines = [f"PARSED S&U TABLE ({source_label}):"]
    current_section = ""
    for r in parsed_rows:
        sec = r.get("section", "")
        if sec != current_section:
            current_section = sec
            lines.append(f"  [{sec.upper()}]")
        mapped = r.get("field_prefix") or "unmapped"
        val = r["value"]
        if isinstance(val, float) and val == int(val):
            val = int(val)
        lines.append(f"    {r['label']}: ${val:,.0f}  → maps to: {mapped}")
    return "\n".join(lines)


def _get_spreadsheet_context(path: Path) -> str:
    """
    Return a compact plain-text dump from an Excel file.
    Priority: S&U sheet first (always included if present), then summary sheet.
    Format: 'LabelCell | ValueCell' per row.  Capped at _MAX_CHARS_PER_FILE.
    Excludes sheets on the exclusion list (basis, assumptions, rent roll, etc.).
    """
    # Skip entire files whose name suggests stale/comparison data
    name_lower = path.stem.lower()
    if any(kw in name_lower for kw in _EXCLUDED_FILE_KEYWORDS):
        return ""

    try:
        from openpyxl import load_workbook  # type: ignore
        wb = load_workbook(str(path), data_only=True, read_only=True)
    except Exception:
        return ""

    sheets_lower = {name.strip().lower(): name for name in wb.sheetnames}

    def _is_excluded_sheet(low: str) -> bool:
        if low in _EXCLUDED_CONTEXT_SHEETS:
            return True
        return any(excl in low for excl in _EXCLUDED_CONTEXT_SHEETS)

    # Identify S&U sheet and best summary sheet (skip excluded sheets)
    su_sheet: str | None = None
    summary_sheet: str | None = None
    for low, real in sheets_lower.items():
        if _is_excluded_sheet(low):
            continue
        if low in _SU_SHEET_NAMES and su_sheet is None:
            su_sheet = real
        if low in _SUMMARY_SHEET_NAMES and low not in _SU_SHEET_NAMES and summary_sheet is None:
            summary_sheet = real
    # If no summary sheet found, use first non-excluded sheet
    if summary_sheet is None:
        for low, real in sheets_lower.items():
            if not _is_excluded_sheet(low) and real != su_sheet:
                summary_sheet = real
                break

    sections: list[str] = []

    def _dump_sheet(sheet_name: str, label: str) -> str:
        try:
            ws = wb[sheet_name]
        except Exception:
            return ""
        lines = [f"[{path.name} -- {label}]"]
        cell_count = 0
        try:
            for row in ws.iter_rows():
                row_vals = [str(c.value).strip() for c in row
                            if c.value is not None and str(c.value).strip()]
                if row_vals:
                    lines.append(" | ".join(row_vals))
                    cell_count += len(row_vals)
                if cell_count >= _MAX_CELLS_PER_SHEET:
                    break
        except Exception:
            pass
        return "\n".join(lines)

    # Always include S&U sheet if found
    if su_sheet:
        sections.append(_dump_sheet(su_sheet, "Sources & Uses"))

    # Include summary sheet if different from S&U
    if summary_sheet and summary_sheet != su_sheet:
        sections.append(_dump_sheet(summary_sheet, "Summary"))

    wb.close()
    text = "\n\n".join(s for s in sections if s)
    return text[:_MAX_CHARS_PER_FILE]


def _get_pdf_context(path: Path) -> str:
    """Return the first _MAX_CHARS_PER_PDF characters of PDF text."""
    try:
        from pypdf import PdfReader  # type: ignore
        reader = PdfReader(str(path))
        pages: list[str] = []
        for page in reader.pages[:8]:
            try:
                pages.append(page.extract_text() or "")
            except Exception:
                pass
        text = "\n".join(pages)
        label = f"[{path.name}]"
        return label + "\n" + text[:_MAX_CHARS_PER_PDF]
    except Exception:
        return ""


# ---------------------------------------------------------------------------
# Candidate formatting
# ---------------------------------------------------------------------------

def _format_candidates(
    candidates: list[dict[str, Any]],
    field_config: dict[str, dict],
) -> str:
    by_field: dict[str, list[dict]] = {fk: [] for fk in field_config}
    for c in candidates:
        fk = c.get("field_key", "")
        if fk in by_field:
            by_field[fk].append(c)

    lines: list[str] = ["CANDIDATES (from keyword scanner):"]
    for fk, hits in by_field.items():
        label = field_config[fk].get("label", fk)
        if not hits:
            lines.append(f"  {fk} ({label}): no candidates found")
        else:
            # Deduplicate by value
            seen: set[str] = set()
            parts: list[str] = []
            for h in hits:
                val_str = str(h.get("value", "")) + "|" + h.get("source", "")
                if val_str in seen:
                    continue
                seen.add(val_str)
                src_file = Path(h.get("source_file", "")).name if h.get("source_file") else ""
                snippet = (h.get("raw_snippet") or "")[:80]
                part = f"{h.get('value')!r} [{h.get('source')} conf={h.get('confidence', 0):.2f}"
                if src_file:
                    part += f" file={src_file}"
                if snippet:
                    part += f" ctx={snippet!r}"
                part += "]"
                parts.append(part)
            lines.append(f"  {fk} ({label}): {'; '.join(parts)}")

    return "\n".join(lines)


# ---------------------------------------------------------------------------
# API key helpers
# ---------------------------------------------------------------------------

def _is_valid_key(key: str) -> bool:
    """Return True only if key looks like a real OpenAI key, not a placeholder."""
    if not key:
        return False
    if len(key) < 40:
        return False
    # Reject obvious placeholders
    low = key.lower()
    for bad in ("paste", "here", "your_key", "placeholder", "example", "insert", "todo", "xxx"):
        if bad in low:
            return False
    # Must start with sk-
    if not key.startswith("sk-"):
        return False
    return True


def _get_api_key() -> str | None:
    # 1. Keyring first — always the authoritative source (env var may be stale
    #    from a parent process started before the key was configured).
    try:
        import keyring  # type: ignore
        key = keyring.get_password("deal_data", "openai_api_key") or ""
        if _is_valid_key(key):
            return key
        key = keyring.get_password("openai", "api_key") or ""
        if _is_valid_key(key):
            return key
    except Exception:
        pass
    # 2. Environment variable fallback (only if it passes validation)
    key = os.environ.get("OPENAI_API_KEY", "")
    if _is_valid_key(key):
        return key
    return None


# ---------------------------------------------------------------------------
# Constraint enforcement helpers
# ---------------------------------------------------------------------------

def _snap_to_allowed(field_key: str, raw_val: Any, cfg: dict) -> Any:
    """Snap a string value to the nearest allowed value, or return fixed_value.
    Returns raw_val unchanged for numeric types or unconstrained fields."""
    # fixed_value always wins
    if cfg.get("fixed_value"):
        return cfg["fixed_value"]

    allowed: list[str] = cfg.get("allowed_values", [])
    if not allowed:
        return raw_val
    if raw_val is None:
        # Field-specific defaults even when AI returned null
        if field_key == "source_type":
            return "Broker"
        if field_key == "loan_purpose":
            return "Acquisition"
        return raw_val

    # Numeric fields — just return as-is (no list snapping)
    if cfg.get("type") == "num":
        return raw_val

    val_str = str(raw_val).strip().lower()

    # 1. Exact case-insensitive match
    for a in allowed:
        if a.lower() == val_str:
            return a

    # 2. SOFR special-case for benchmark_index
    if field_key == "benchmark_index" and "sofr" in val_str:
        if "3m" in val_str or "3 m" in val_str:
            return "3M Term SOFR"
        return "1M Term SOFR"

    # 3. Treasury special-case for benchmark_index
    if field_key == "benchmark_index" and "treasury" in val_str:
        for token in ["10y", "10-y", "10 y", "10yr", "10-yr", "10year"]:
            if token in val_str:
                return "10Y Treasury"
        for token in ["7y", "7-y", "7 y", "7yr", "7-yr", "7year"]:
            if token in val_str:
                return "7Y Treasury"
        for token in ["5y", "5-y", "5 y", "5yr", "5-yr", "5year"]:
            if token in val_str:
                return "5Y Treasury"
        return "5Y Treasury"  # default treasury

    # 4. Partial substring match
    for a in allowed:
        if a.lower() in val_str or val_str in a.lower():
            return a

    # 5. hillcrest_position — snap to most-senior matching tranche
    if field_key == "hillcrest_position":
        # 'First Mortgage' and '1st Mortgage' are common email aliases for Senior Loan
        if "first mortgage" in val_str or "1st mortgage" in val_str:
            return "Senior Loan"

        _SENIORITY = [
            "Senior Loan",
            "B-Note",
            "Senior Mezzanine Loan",
            "Mezzanine Loan",
            "Junior Mezzanine Loan",
            "Preferred Equity",
        ]
        # check from most to least senior for a partial match
        for pos in _SENIORITY:
            if pos.lower() in val_str:
                return pos
        # keyword shortcuts
        if "senior" in val_str and "mezz" not in val_str:
            return "Senior Loan"
        if "b-note" in val_str or "b note" in val_str:
            return "B-Note"
        if "junior" in val_str or "jr" in val_str:
            return "Junior Mezzanine Loan"
        if "mezz" in val_str:
            return "Mezzanine Loan"
        if "pref" in val_str or "equity" in val_str:
            return "Preferred Equity"
        return "Senior Loan"  # safest default

    # 6. Field-specific fallbacks
    if field_key == "loan_purpose":
        # Map refinance-indicating phrases to Refinance
        _REFI_INDICATORS = (
            "repayment", "retire", "payoff", "pay off", "pay down",
            "refinanc", "refi", "debt repayment", "mortgage repayment",
            "loan repayment",
        )
        if any(ind in val_str for ind in _REFI_INDICATORS):
            return "Refinance"
        # bridge/construction loans are usually for acquisitions
        return "Acquisition"
    if field_key == "source_type":
        return "Broker"  # Northmarq, JLL, CBRE, etc. are all brokers

    # 7. Fall back to first allowed value
    return allowed[0]


# ---------------------------------------------------------------------------
# Main entry point
# ---------------------------------------------------------------------------

def ai_resolve_fields(
    candidates: list[dict[str, Any]],
    field_config: dict[str, dict],
    spreadsheet_paths: list[Path],
    om_paths: list[Path],
    openai_model: str | None = None,
    email_bodies: list[str] | None = None,
    vision_ocr_blocks: list[str] | None = None,
) -> tuple[list[ExtractedField], str | None]:
    """
    Resolve all fields using GPT-4o-mini.

    Args:
        vision_ocr_blocks: structured text from GPT-4o vision OCR of email images.
            These are injected as high-priority context (marked [Email Image S&U]).

    Returns (resolved_fields, error_message).
    error_message is None on success; on failure the caller should fall back
    to the rule-based resolver.
    """
    api_key = _get_api_key()
    if not api_key:
        return [], "No OpenAI API key found (set OPENAI_API_KEY env var or store via keyring)"

    model = openai_model or os.environ.get("DEAL_DATA_OPENAI_MODEL", "gpt-4o-mini")

    # ---- Build candidates block ----
    candidates_text = _format_candidates(candidates, field_config)

    # ---- Parse S&U tables from spreadsheets ----
    all_parsed_su: list[dict[str, Any]] = []
    parsed_su_blocks: list[str] = []
    for p in spreadsheet_paths:
        parsed = _parse_su_table(p)
        if parsed:
            all_parsed_su.extend(parsed)
            parsed_su_blocks.append(_format_parsed_su(parsed, p.name))

    # ---- Build raw context block ----
    raw_parts: list[str] = ["\nRAW SOURCE CONTEXT:"]

    # Include parsed S&U as a high-priority structured section
    if parsed_su_blocks:
        raw_parts.append("\n".join(parsed_su_blocks))

    for p in spreadsheet_paths:
        ctx = _get_spreadsheet_context(p)
        if ctx:
            raw_parts.append(ctx)
    for p in om_paths:
        ctx = _get_pdf_context(p)
        if ctx:
            raw_parts.append(ctx)

    # Include email bodies as additional context (may contain S&U tables, etc.)
    if email_bodies:
        for eb in email_bodies[:5]:
            if eb.strip():
                raw_parts.append(eb[:_MAX_CHARS_PER_EMAIL])

    # Include vision OCR results as HIGH-PRIORITY structured context
    if vision_ocr_blocks:
        for vb in vision_ocr_blocks:
            if vb.strip():
                raw_parts.append(vb)

    raw_context = "\n\n".join(raw_parts)

    user_message = candidates_text + "\n\n" + raw_context

    system_prompt = _SYSTEM_PROMPT.replace("{field_list}", _build_field_list())

    # DEBUG: write prompt to temp file for inspection
    try:
        import tempfile, datetime
        _dbg = Path(tempfile.gettempdir()) / f"dd_prompt_{datetime.datetime.now().strftime('%H%M%S')}.txt"
        _dbg.write_text(user_message, encoding="utf-8")
        print(f"  [AI] Prompt ({len(user_message)} chars) -> {_dbg}", flush=True)
    except Exception:
        pass

    # ---- Call API ----
    try:
        from openai import OpenAI  # type: ignore
        client = OpenAI(api_key=api_key)
        response = client.chat.completions.create(
            model=model,
            response_format={"type": "json_object"},
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user",   "content": user_message},
            ],
            temperature=0,
            max_tokens=2000,
        )
        raw_json = response.choices[0].message.content or "{}"
    except Exception as exc:
        return [], f"OpenAI API error: {exc}"

    # ---- Parse response ----
    try:
        ai_values: dict[str, Any] = json.loads(raw_json)
    except Exception as exc:
        return [], f"Failed to parse AI response as JSON: {exc}\nRaw: {raw_json[:300]}"

    # ---- Build ExtractedField list ----
    resolved: list[ExtractedField] = []
    for field_key, cfg in field_config.items():
        raw_val = ai_values.get(field_key)

        # Coerce numeric fields
        value: Any = None
        if raw_val is not None:
            if cfg.get("type") == "num":
                try:
                    value = float(str(raw_val).replace(",", "").replace("$", "").strip())
                    if value == int(value):
                        value = int(value)
                    # Apply minimum dollar floor for monetary S&U fields:
                    # any _initial or _future value below $10,000 is certainly
                    # a page number, unit count, or spreadsheet artifact.
                    if (field_key.endswith("_initial") or field_key.endswith("_future")):
                        if abs(value) < 10_000:
                            value = None
                except (ValueError, TypeError):
                    value = None
            else:
                value = str(raw_val).strip() if str(raw_val).strip() else None

        # Enforce allowed_values / fixed_value constraints
        value = _snap_to_allowed(field_key, value, cfg)

        resolved.append(ExtractedField(
            field_key=field_key,
            label=cfg.get("label", field_key),
            cell=cfg.get("cell", ""),
            value=value,
            source="ai",
            confidence=0.85 if value is not None else 0.0,
        ))

    return resolved, None
