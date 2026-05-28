from __future__ import annotations

"""
email_extractor.py — Extract deal facts from Outlook emails.

Reuses Greenlight_Memo's win32com-based email scraping approach, extending it
to pull structured field values via targeted regex over email bodies.

Includes image extraction for S&U tables embedded as inline images in emails,
which are sent to GPT-4o vision for OCR.
"""

import base64
import re
import tempfile
from pathlib import Path
from typing import Any

from deal_data.io_utils import coerce_numeric, safe_str
from deal_data.constants import REGEX_CONFIDENCE

SOURCE = "email"

# ---------------------------------------------------------------------------
# Regex patterns for extracting field values from email body text.
# Patterns are intentionally looser than OM patterns since email prose varies.
# ---------------------------------------------------------------------------

_DOLLAR = r"\$\s*[\d,]+(?:\.\d+)?\s*(?:million|mm|m|k|b)?"
_YEAR = r"(?:19|20)\d{2}"

_EMAIL_PATTERNS: dict[str, list[str]] = {
    # deal_name (C7) intentionally omitted — that cell is managed outside this pipeline
    "address": [
        r"(?:address|property|located at)[:\s]+([0-9][^\n,]{5,80})",
    ],
    "city": [
        r"(?:city)[:\s]+([A-Za-z\s]{2,40})",
        r"in\s+([A-Za-z][a-z\s]{2,30}),\s*[A-Z]{2}\b",
    ],
    "state": [
        r",\s*([A-Z]{2})\s+\d{5}",
        r"\b([A-Z]{2})\s+\d{5}\b",
    ],
    "zip": [
        r"\b(\d{5}(?:-\d{4})?)\b",
    ],
    "property_type": [
        r"(?:property type|asset type)[:\s]+(multifamily|multi-family|apartment|office|retail|industrial|mixed.use|hotel|self.storage)[^\n]{0,30}",
        r"\b(multifamily|multi-family|apartment|office|retail|industrial|mixed.use)\b",
    ],
    "yr_built_reno": [
        r"(?:year built|yr built|vintage|built in|renovated)[:\s]+(" + _YEAR + r"(?:\s*/\s*" + _YEAR + r")?)",
    ],
    "loan_purpose": [
        r"(?:loan purpose|purpose)[:\s]+(acquisition|refinance|refi|bridge|construction|value.add)[^\n]{0,30}",
        # Refinance-indicating phrases
        r"(repayment\s+of\s+(?:existing\s+)?(?:debt|mortgage|loan|indebtedness))",
        r"(retire\s+(?:existing\s+)?(?:debt|mortgage|loan))",
        r"(pay\s*(?:off|down)\s+(?:the\s+)?(?:existing\s+)?(?:debt|mortgage|loan))",
        r"(refinanc(?:e|ing)\s+(?:of\s+)?(?:the\s+)?(?:existing\s+)?(?:debt|mortgage|loan|property))",
        r"(debt\s+repayment|mortgage\s+repayment|loan\s+repayment)",
        # Standalone "Refi" or "Refinance" in subject lines / body (e.g. "Denver Refi")
        r"\b(refi(?:nance)?)\b",
    ],
    "source": [
        r"(?:lender|bank|capital source)[:\s]+([A-Za-z][^\n]{2,50})",
    ],
    "source_type": [
        r"(?:source type|lender type)[:\s]+([A-Za-z][^\n]{2,40})",
        r"\b(bank|credit union|life company|life co|debt fund|bridge fund|agency|cmbs)\b",
    ],
    "sponsor": [
        r"(?:borrower|sponsor|guarantor|client|developer)[:\s]+([A-Za-z][^\n]{3,60})",
    ],
    "capital_account": [
        r"(?:capital account|account|fund|vehicle)[:\s]+([A-Za-z][^\n]{2,40})",
    ],
    "loan_type": [
        r"(?:loan type|rate type)[:\s]+(fixed|floating|variable|adjustable)",
        r"\b(fixed.rate|floating.rate|variable.rate)\b",
    ],
    "term_yr": [
        r"(?:term|loan term)[:\s]+(\d{1,2}(?:[+\-]\d{1,2})*(?:\s*[+\-]\s*\d{1,2})*)\s*(?:-year|year|yr|yrs)?",
        r"(\d{1,2}(?:\s*\+\s*\d{1,2})+)[- ]year",
        r"(\d{1,2})[- ]year\s+(?:loan|term|bridge|construction)",
    ],
    "benchmark_index": [
        # explicit 1M/3M SOFR or treasury with tenor
        r"(?:benchmark|index|rate index|priced (?:at|over)|pricing)[:\s]+"
        r"(1m\s*(?:term\s*)?sofr|3m\s*(?:term\s*)?sofr"
        r"|10[\-\s]?y(?:ear)?\s*treasury|7[\-\s]?y(?:ear)?\s*treasury|5[\-\s]?y(?:ear)?\s*treasury)",
        # standalone "1M SOFR" / "3M SOFR"
        r"\b(1m\s*(?:term\s*)?sofr|3m\s*(?:term\s*)?sofr)\b",
        # bare "SOFR" — normaliser will map to 1M Term SOFR
        r"\b(sofr)\b",
        # treasury with tenor
        r"\b(10[\-\s]?y(?:r|ear)?\s*treasury|7[\-\s]?y(?:r|ear)?\s*treasury"
        r"|5[\-\s]?y(?:r|ear)?\s*treasury)\b",
    ],
    "hillcrest_position": [
        # Explicit labeling: "position: Senior Loan" / "HC Position: Mezz" / "role: First Mortgage"
        r"(?:position|role|holding|lender\s+position|hillcrest\s+(?:is|will\s+be|holds?|position))[:\s]+"
        r"(senior\s+(?:mezz(?:anine)?\s+)?loan|first\s+mortgage|1st\s+mortgage|b[\-\s]note"
        r"|mezzanine\s+loan|junior\s+mezz(?:anine)?\s+loan|senior\s+mezzanine\s+loan|preferred\s+equity)",
        # "Hillcrest [will hold / is in / takes] a Senior Loan / First Mortgage"
        r"hillcrest[^\n]{0,30}(senior\s+loan|first\s+mortgage|1st\s+mortgage|b[\-\s]note"
        r"|senior\s+mezzanine\s+loan|junior\s+mezzanine\s+loan|mezzanine\s+loan|preferred\s+equity)",
        # "our [position / piece / tranche] is a Senior Loan / First Mortgage"
        r"our\s+(?:position|piece|tranche|loan)[^\n]{0,20}"
        r"(senior\s+loan|first\s+mortgage|1st\s+mortgage|b[\-\s]note|mezzanine\s+loan|preferred\s+equity)",
        # Structured term-sheet row: "HC: Senior Loan" or "Hillcrest: First Mortgage"
        r"^(?:hc|hillcrest)\s*:[^\n]{0,20}"
        r"(senior\s+loan|first\s+mortgage|1st\s+mortgage|b[\-\s]note"
        r"|senior\s+mezzanine|mezzanine\s+loan|junior\s+mezzanine|preferred\s+equity)",
        # Labelled row: "Loan Type: First Mortgage" / "Structure: Senior Loan"
        r"(?:loan\s+type|structure|tranche|piece)\s*:\s*"
        r"(senior\s+loan|first\s+mortgage|1st\s+mortgage|b[\-\s]note|senior\s+mezzanine\s+loan"
        r"|junior\s+mezzanine\s+loan|mezzanine\s+loan|preferred\s+equity)",
        # Last resort: standalone mention (low SNR — AI must validate with deal structure context)
        r"\b(senior\s+loan|first\s+mortgage|1st\s+mortgage|b[\-\s]note|senior\s+mezzanine\s+loan"
        r"|junior\s+mezzanine\s+loan|mezzanine\s+loan|preferred\s+equity)\b",
    ],
    "senior_loan_rate": [
        # All-in rate: "rate: 8.50%" / "interest rate: 8.50%"
        r"(?:senior\s+(?:loan\s+)?rate|all[\-\s]in\s+rate|interest\s+rate|coupon|rate)[:\s]+"
        r"(\d{1,2}\.\d{1,3})\s*%?",
        r"all[\-\s]in\s+(?:rate\s+of\s+)?(\d{1,2}\.\d{1,3})\s*%",
        # SOFR + spread pattern — also proves floating rate
        r"(?:sofr|benchmark)\s*\+\s*(\d{1,2}\.\d{1,3})\s*%",
        r"(?:spread|margin|pricing)[:\s\+]+(\d{1,2}\.\d{1,3})\s*%",
        r"\+(\d{1,2}\.\d{1,3})\s*%\s+(?:over|above)\s+(?:sofr|benchmark)",
        # Spread as basis points: "SOFR + 350bps" / "spread: 350bps" / "350 basis points"
        r"(?:sofr|benchmark)\s*\+\s*(\d{2,4})\s*(?:bps?|basis\s*points?)",
        r"(?:spread|margin|pricing)[:\s\+]+(\d{2,4})\s*(?:bps?|basis\s*points?)",
        r"(\d{2,4})\s*(?:bps?|basis\s*points?)\s+(?:over|above)\s+(?:sofr|benchmark)",
    ],
    "mezzanine_rate": [
        r"(?:mezz(?:anine)?\s+(?:loan\s+)?rate|mezz\s+coupon|"
        r"mezzanine\s+interest\s+rate)[:\s]+(\d{1,2}\.\d{1,3})\s*%?",
        r"(?:mezz|mezzanine)[^\n]{0,40}(\d{1,2}\.\d{1,3})\s*%",
    ],
    "junior_mezz_rate": [
        r"(?:junior\s+mezz(?:anine)?\s+rate|preferred\s+equity\s+rate"
        r"|pref(?:erred)?\s+rate|jr\.?\s+mezz\s+rate)[:\s]+(\d{1,2}\.\d{1,3})\s*%?",
        r"(?:junior\s+mezz|preferred\s+equity|pref\s+equity)[^\n]{0,40}(\d{1,2}\.\d{1,3})\s*%",
    ],
    "senior_loan_initial": [
        r"(?:senior loan|loan amount|loan size|total loan)[:\s]+(" + _DOLLAR + r")",
        r"(?:asking|request(?:ing)?)\s+(" + _DOLLAR + r")\s+(?:senior|loan|bridge)",
        # CRE subject-line convention: "$14MM - Denver Refi" / "$25M Bridge"
        # Dollar amount within 60 chars of refi/bridge/loan/acquisition context
        r"(" + _DOLLAR + r")\s*[\-–—,\s]{0,5}(?:[A-Za-z\s]{0,40})"
        r"(?:refi(?:nance)?|bridge|loan|acquisition|mezz|construction)\b",
        r"(?:refi(?:nance)?|bridge|loan|acquisition|construction)\s*[\-–—,\s]{0,5}"
        r"(" + _DOLLAR + r")",
    ],
    "senior_loan_future": [
        r"(?:future funding|future draw|holdback|earnout)[:\s]+(" + _DOLLAR + r")",
    ],
    "mezzanine_initial": [
        r"(?:mezz|mezzanine)[:\s]+(" + _DOLLAR + r")",
    ],
    "purchase_initial": [
        r"(?:purchase price|asking price|acquisition price)[:\s]+(" + _DOLLAR + r")",
        # Refinance: existing debt / loan payoff
        r"(?:existing debt|existing loan|loan payoff|payoff amount|current balance|outstanding balance|existing mortgage|current debt)[:\s]+(" + _DOLLAR + r")",
    ],
    "architecture_initial": [
        r"(?:soft cost|architecture|a&e|design fee|engineering|professional fee)[:\s]+(" + _DOLLAR + r")",
    ],
    "capex_initial": [
        r"(?:capex|renovation|rehab|improvement|capital ex|hard cost|construction cost)[:\s]+(" + _DOLLAR + r")",
    ],
    "capex_future": [
        r"(?:capex|renovation|rehab|improvement|capital ex)[^\n]{0,40}(?:future|holdback)[:\s]+(" + _DOLLAR + r")",
    ],
    "estimated_initial": [
        r"(?:interest reserve|operating reserve|contingency|replacement reserve|debt service reserve|estimated cost)[:\s]+(" + _DOLLAR + r")",
    ],
    "closing_initial": [
        r"(?:closing cost|financing cost|loan fee|origination|closing & financing|closing and financing)[:\s]+(" + _DOLLAR + r")",
    ],
    "title_initial": [
        r"(?:title|recording|title insurance|title/misc)[:\s]+(" + _DOLLAR + r")",
    ],
    "sofr_cap_initial": [
        r"(?:sofr cap|rate cap|interest rate cap|cap premium)[:\s]+(" + _DOLLAR + r")",
    ],
}


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def extract_from_emails(
    deal_name: str,
    model_name: str | None,
    field_config: dict[str, dict],
    folder_name: str = "Inbox",
    max_items: int = 500,
    max_results: int = 10,
    extra_keywords: list[str] | None = None,
) -> tuple[list[dict[str, Any]], list[str], list[dict[str, Any]]]:
    """
    Scrape Outlook for emails related to this deal and extract field values.
    Returns (candidates, email_bodies, email_images):
      - candidates: regex-extracted field values
      - email_bodies: combined subject+body strings for AI context
      - email_images: base64-encoded inline images for vision OCR
    Returns ([], [], []) if Outlook COM is unavailable.

    extra_keywords: additional words to match on (address, lender name, etc.)
    that won't appear in the deal folder name but do appear in broker emails.
    """
    emails = _scrape_emails(deal_name, model_name, folder_name, max_items, max_results, extra_keywords or [])
    if not emails:
        return [], [], []

    all_candidates: list[dict[str, Any]] = []
    for email in emails:
        body = email.get("body", "")
        subject = email.get("subject", "")
        combined_text = f"{subject}\n{body}"
        received = email.get("received_time", "")

        for field_key, cfg in field_config.items():
            if field_key not in _EMAIL_PATTERNS:
                continue
            field_type = cfg.get("type", "str")
            hit = _regex_extract_email(field_key, combined_text, field_type)
            if hit is None:
                continue

            # Normalize loan_purpose — map refinance-related phrases
            if field_key == "loan_purpose" and isinstance(hit["value"], str):
                v = hit["value"].strip().lower()
                _REFI_INDICATORS = (
                    "repayment", "retire", "payoff", "pay off", "pay down",
                    "refinanc", "refi", "debt repayment", "mortgage repayment",
                    "loan repayment",
                )
                if any(ind in v for ind in _REFI_INDICATORS):
                    hit["value"] = "Refinance"

            # Normalize benchmark_index to exact allowed values
            if field_key == "benchmark_index" and isinstance(hit["value"], str):
                v = hit["value"].strip().lower()
                if "sofr" in v:
                    hit["value"] = "3M Term SOFR" if "3m" in v else "1M Term SOFR"
                elif "treasury" in v or "treas" in v:
                    if any(t in v for t in ["10y", "10-y", "10 y", "10yr"]):
                        hit["value"] = "10Y Treasury"
                    elif any(t in v for t in ["7y", "7-y", "7 y", "7yr"]):
                        hit["value"] = "7Y Treasury"
                    else:
                        hit["value"] = "5Y Treasury"

            all_candidates.append({
                "field_key": field_key,
                "value": hit["value"],
                "confidence": REGEX_CONFIDENCE * email.get("score", 0.7),
                "raw_snippet": hit["snippet"],
                "source": SOURCE,
                "source_file": f"Outlook:{email.get('subject', '')} ({received})",
            })

        # ---- Implicit signals from email body ----
        # If the email mentions "SOFR + <rate>", that proves:
        #   a) benchmark_index = SOFR (already captured above)
        #   b) loan_type = Floating (emit a high-confidence candidate)
        _sofr_plus = re.search(
            r"\bsofr\s*\+\s*\d", combined_text, re.IGNORECASE
        )
        if _sofr_plus:
            all_candidates.append({
                "field_key": "loan_type",
                "value": "Floating",
                "confidence": REGEX_CONFIDENCE * email.get("score", 0.7),
                "raw_snippet": _sofr_plus.group(0).strip(),
                "source": SOURCE,
                "source_file": f"Outlook:{email.get('subject', '')} ({received})",
            })

    # Collect email bodies for AI resolver context (so it can see S&U tables etc.)
    email_bodies: list[str] = []
    for email in emails[:5]:  # top 5 most relevant
        body = email.get("body", "")
        subject = email.get("subject", "")
        if body.strip():
            email_bodies.append(f"[Email: {subject}]\n{body[:4000]}")

    # ---- Extract inline images from top emails (for vision OCR) ----
    # Deduplicate by content hash — forwarded/replied emails often carry the
    # same inline images, and we don't want to send duplicates to the vision API.
    email_images: list[dict[str, Any]] = []
    seen_b64_prefix: set[str] = set()  # first 200 chars of base64 = unique ID
    for email in emails[:3]:  # top 3 most relevant — limit API calls
        images = email.get("images", [])
        for img in images:
            b64_prefix = img["data_b64"][:200]
            if b64_prefix in seen_b64_prefix:
                continue  # duplicate image from forwarded/replied email
            seen_b64_prefix.add(b64_prefix)
            email_images.append({
                "data_b64": img["data_b64"],
                "mime_type": img["mime_type"],
                "filename": img.get("filename", "inline_image"),
                "size_bytes": img.get("size_bytes", 0),
                "email_subject": email.get("subject", ""),
            })

    if email_images:
        print(f"  [email] Extracted {len(email_images)} image(s) from top emails for vision OCR", flush=True)

    return all_candidates, email_bodies, email_images


# ---------------------------------------------------------------------------
# Outlook scraping (adapted from Greenlight email_scrape.py)
# ---------------------------------------------------------------------------

def _scrape_emails(
    deal_name: str,
    model_name: str | None,
    folder_name: str,
    max_items: int,
    max_results: int,
    extra_keywords: list[str],
) -> list[dict[str, Any]]:
    try:
        import win32com.client  # type: ignore
    except ImportError:
        return []

    normalized_deal  = _normalize_key(deal_name)
    normalized_model = _normalize_key(Path(model_name).stem if model_name else deal_name)
    norm_extras      = [_normalize_key(k) for k in extra_keywords if k.strip()]

    try:
        namespace = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        folders = _get_folder(namespace, folder_name)
    except Exception:
        return []

    if not folders:
        return []

    matches: list[dict[str, Any]] = []
    seen_ids: set[str] = set()

    for folder in folders:
        try:
            items = folder.Items
            items.Sort("[ReceivedTime]", True)
        except Exception:
            continue
        seen_in_folder = 0
        for item in items:
            if seen_in_folder >= max_items:
                break
            seen_in_folder += 1
            try:
                subject  = str(getattr(item, "Subject",      "") or "")
                body     = str(getattr(item, "Body",         "") or "")
                received = str(getattr(item, "ReceivedTime", "") or "")
                sender   = str(getattr(item, "SenderName",   "") or "")
            except Exception:
                continue
            if not subject.strip():
                continue
            uid = subject[:80] + str(received)[:20]
            if uid in seen_ids:
                continue

            score = _subject_match_score(subject, normalized_deal, normalized_model)
            if score < 0.25:
                # Fall back to body scan — broker emails often have generic subjects
                body_score = _body_match_score(body, normalized_deal, normalized_model)
                if body_score < 0.25:
                    # Last resort: check extra_keywords in subject + body
                    score = _keyword_match_score(f"{subject}\n{body[:3000]}", norm_extras)
                    if score < 0.25:
                        continue
                else:
                    score = body_score
            seen_ids.add(uid)
            matches.append({
                "subject":       subject,
                "body":          body,
                "received_time": received,
                "sender":        sender,
                "score":         round(score, 4),
                "_com_item":     item,  # keep COM ref for image extraction
            })

    matches.sort(key=lambda r: r["score"], reverse=True)
    top = matches[:max_results]

    # ---- Extract inline images from top matches ----
    for m in top[:3]:  # only top 3 to limit overhead
        m["images"] = _extract_images_from_item(m.pop("_com_item", None))

    # Drop COM refs from remaining matches (not needed)
    for m in top[3:]:
        m.pop("_com_item", None)

    top_display = top[:3]
    print(
        f"  [email] deal='{deal_name}'  folders_searched={len(folders)}"
        f"  total_matches={len(matches)}"
        + (f"  top_matches={[(m['subject'][:60], round(m['score'],2)) for m in top_display]}" if top_display else "  (no matches — check deal name vs email subject/body)")
        , flush=True
    )
    return top


# ---------------------------------------------------------------------------
# Image extraction from Outlook COM items
# ---------------------------------------------------------------------------

# Minimum image size (bytes) to consider — skip tiny signature icons but
# capture small S&U / capital stack graphics (often 5-10KB in broker emails)
_MIN_IMAGE_BYTES = 3_000  # 3 KB
# Maximum image size to send to vision API (avoid huge screenshots)
_MAX_IMAGE_BYTES = 10_000_000  # 10 MB
# Image MIME types to extract
_IMAGE_EXTENSIONS: dict[str, str] = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".bmp": "image/bmp",
    ".tiff": "image/tiff",
    ".tif": "image/tiff",
    ".webp": "image/webp",
}


def _extract_images_from_item(com_item: Any) -> list[dict[str, Any]]:
    """
    Extract inline and attached images from an Outlook mail item.

    Returns a list of dicts with keys:
      - data_b64: base64-encoded image data
      - mime_type: MIME type string
      - filename: original filename
      - size_bytes: size in bytes

    Filters out small images (signatures/logos) and non-image attachments.
    """
    if com_item is None:
        return []

    images: list[dict[str, Any]] = []
    tmp_dir = Path(tempfile.gettempdir()) / "deal_data_email_images"
    tmp_dir.mkdir(parents=True, exist_ok=True)

    try:
        attachments = com_item.Attachments
        if not attachments or attachments.Count == 0:
            return []

        for i in range(1, attachments.Count + 1):  # COM is 1-indexed
            try:
                att = attachments.Item(i)
                filename = str(getattr(att, "FileName", "") or "")
                if not filename:
                    continue

                ext = Path(filename).suffix.lower()
                mime_type = _IMAGE_EXTENSIONS.get(ext)
                if not mime_type:
                    continue  # skip non-image attachments

                # Save to temp file to read bytes
                tmp_path = tmp_dir / f"att_{i}_{filename}"
                att.SaveAsFile(str(tmp_path))

                size = tmp_path.stat().st_size
                if size < _MIN_IMAGE_BYTES:
                    tmp_path.unlink(missing_ok=True)
                    continue  # too small — likely a logo or icon
                if size > _MAX_IMAGE_BYTES:
                    tmp_path.unlink(missing_ok=True)
                    continue  # too large

                data = tmp_path.read_bytes()
                tmp_path.unlink(missing_ok=True)

                images.append({
                    "data_b64": base64.b64encode(data).decode("ascii"),
                    "mime_type": mime_type,
                    "filename": filename,
                    "size_bytes": size,
                })
            except Exception:
                continue  # skip problematic attachments

    except Exception as exc:
        print(f"  [email] Image extraction error: {exc}", flush=True)

    if images:
        desc = [(img["filename"], f"{img['size_bytes']/1024:.0f}KB") for img in images]
        print(f"  [email] Found {len(images)} image(s): {desc}", flush=True)

    return images


def _get_folder(namespace: Any, folder_name: str) -> Any:
    """Return ALL mail folders recursively from Inbox and Sent Items.
    Broker emails are often filed in deal-specific subfolders, so we walk
    the entire folder tree rather than just top-level."""

    def _recurse(folder, depth=0, max_depth=6):
        result = [folder]
        if depth >= max_depth:
            return result
        try:
            for sub in folder.Folders:
                result.extend(_recurse(sub, depth + 1, max_depth))
        except Exception:
            pass
        return result

    try:
        inbox = namespace.GetDefaultFolder(6)   # 6 = olFolderInbox
        sent  = namespace.GetDefaultFolder(5)   # 5 = olFolderSentMail
        folders = []
        for root in (inbox, sent):
            folders.extend(_recurse(root))
        return folders
    except Exception:
        return []


def _normalize_key(text: str) -> str:
    return re.sub(r"[^a-z0-9\s]", " ", text.lower()).strip()


def _keyword_match_score(text: str, norm_keywords: list[str]) -> float:
    """Score based on how many extra_keywords appear in the combined text.
    Each matching keyword contributes equally. Score capped at 0.70."""
    if not norm_keywords:
        return 0.0
    norm_text = _normalize_key(text)
    matched = sum(1 for kw in norm_keywords if kw and kw in norm_text)
    if matched == 0:
        return 0.0
    return min(0.70, 0.30 + 0.20 * matched)


def _body_match_score(body: str, norm_deal: str, norm_model: str) -> float:
    """Score based on deal-name tokens found in the first 3000 chars of the body.
    Scores are dampened vs subject matches (body is noisier)."""
    _STOP = {"at", "the", "in", "of", "a", "an", "and", "or", "for", "to", "by",
             "re", "fw", "fwd", "wip", "with", "on", "from", "via", "its", "is"}
    _GENERIC = {"valley", "park", "ridge", "hills", "apartments", "apts", "tower",
                "towers", "place", "center", "village", "square", "bay", "lake",
                "point", "heights", "view", "grand", "manor", "crossing", "commons",
                "gardens", "estates", "reserve", "grove", "meadow", "springs",
                "landing", "pointe", "terrace", "lofts", "flats", "walk", "run",
                "court", "way", "properties", "property", "project", "phase"}

    snippet = _normalize_key(body[:3000])
    deal_tokens = set(norm_deal.split()) - _STOP
    body_tokens = set(snippet.split()) - _STOP

    if not deal_tokens or not body_tokens:
        return 0.0

    matched = deal_tokens & body_tokens
    if not matched:
        return 0.0

    if len(matched) == 1 and matched.issubset(_GENERIC):
        return 0.0

    overlap_ratio = len(matched) / max(len(deal_tokens), 1)
    # Dampen body score — body is noisier than subject, lower effective confidence
    return min(0.75, (overlap_ratio + 0.05) * 0.80)


def _subject_match_score(subject: str, norm_deal: str, norm_model: str) -> float:
    # Stopwords that should not count as meaningful matching tokens
    _STOP = {"at", "the", "in", "of", "a", "an", "and", "or", "for", "to", "by",
             "re", "fw", "fwd", "wip", "with", "on", "from", "via", "its", "is"}
    # Generic property-name words that are NOT distinctive enough to match alone
    _GENERIC = {"valley", "park", "ridge", "hills", "apartments", "apts", "tower",
                "towers", "place", "center", "village", "square", "bay", "lake",
                "point", "heights", "view", "grand", "manor", "crossing", "commons",
                "gardens", "estates", "reserve", "grove", "meadow", "springs",
                "landing", "pointe", "terrace", "lofts", "flats", "walk", "run",
                "court", "way", "properties", "property", "project", "phase"}

    norm_subj   = _normalize_key(subject)
    deal_tokens = set(norm_deal.split()) - _STOP
    subj_tokens = set(norm_subj.split())  - _STOP

    if not deal_tokens or not subj_tokens:
        return 0.0

    matched = deal_tokens & subj_tokens
    if not matched:
        return 0.0

    # Single-token match is only accepted if that token is distinctive
    # (not a generic location/property word). This prevents "valley" alone
    # in "Happy Valley" from matching "Atria at Crabtree Valley", while still
    # allowing a distinctive name like "atria" to match on its own.
    if len(matched) == 1 and matched.issubset(_GENERIC):
        return 0.0

    overlap_ratio = len(matched) / max(len(deal_tokens), 1)
    return min(1.0, overlap_ratio + 0.10)


# ---------------------------------------------------------------------------
# Regex extraction from email text
# ---------------------------------------------------------------------------

def _regex_extract_email(
    field_key: str, text: str, field_type: str
) -> dict[str, Any] | None:
    patterns = _EMAIL_PATTERNS.get(field_key, [])
    for pattern in patterns:
        try:
            match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
        except re.error:
            continue
        if not match:
            continue
        raw = match.group(1).strip() if match.lastindex else match.group(0).strip()
        if not raw:
            continue
        if field_type == "num":
            coerced = coerce_numeric(raw)
            if coerced is None:
                continue
            # Basis-points to percent conversion for rate fields:
            # values like 350 (bps) should become 3.50 (%)
            _RATE_FIELDS = {"senior_loan_rate", "mezzanine_rate", "junior_mezz_rate",
                            "hillcrest_spread", "benchmark_spread"}
            if field_key in _RATE_FIELDS and coerced >= 10:
                coerced = round(coerced / 100, 4)
            return {"value": coerced, "snippet": match.group(0).strip()}
        else:
            return {"value": raw, "snippet": match.group(0).strip()}
    return None
