from __future__ import annotations

"""
ingest.py — File discovery and text extraction for Deal_Data.

Responsible for:
  1. Auto-identifying the deal folder from the model file path
     (mirrors Greenlight_Memo's folder resolution logic).
  2. Discovering spreadsheet files (.xlsx/.xls/.xlsm/.csv).
  3. Discovering OM/PDF files.
  4. Extracting raw text from PDFs for downstream regex + AI extraction.
"""

import ctypes
import os
import re
import urllib.parse
from pathlib import Path

from deal_data.constants import (
    DEFAULT_OM_RELATIVE_PATH,
    DEFAULT_SPREADSHEET_RELATIVE_PATHS,
    SPREADSHEET_EXTENSIONS,
    default_deals_root,
)


# ---------------------------------------------------------------------------
# OneDrive / SharePoint cloud-file guard
# ---------------------------------------------------------------------------

# Windows file attribute flags that indicate a cloud-only placeholder.
# Reading such a file triggers a full download — skip them entirely.
_RECALL_ON_DATA_ACCESS  = 0x400000   # FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS
_RECALL_ON_OPEN         = 0x040000   # FILE_ATTRIBUTE_RECALL_ON_OPEN
_CLOUD_FLAGS = _RECALL_ON_DATA_ACCESS | _RECALL_ON_OPEN

def is_locally_available(path: Path) -> bool:
    """
    Return True if the file is fully synced locally (safe to open without
    triggering a download).  Always returns True on non-Windows platforms.
    """
    try:
        attrs = ctypes.windll.kernel32.GetFileAttributesW(str(path))  # type: ignore
        if attrs == 0xFFFFFFFF:   # INVALID_FILE_ATTRIBUTES
            return False
        return not bool(attrs & _CLOUD_FLAGS)
    except Exception:
        return True   # non-Windows or ctypes unavailable — assume local


# ---------------------------------------------------------------------------
# SharePoint / OneDrive URL → local path conversion
# ---------------------------------------------------------------------------

def normalize_model_path(model_file_path: str) -> str:
    """
    If model_file_path is a SharePoint/OneDrive URL, convert it to the
    equivalent local synced path.  Otherwise return as-is.

    SharePoint URL like:
      https://saludagrade.sharepoint.com/.../Deals/Deals/Livano Wildwood/Model/file.xlsm
    is converted to:
      <DEALS_ROOT>/Livano Wildwood/Model/file.xlsm
    """
    path = model_file_path.strip()
    if not (path.startswith("http://") or path.startswith("https://")):
        return path

    # URL-decode percent-encoded characters (%20 → space, etc.)
    decoded = urllib.parse.unquote(path)

    # Find the segment after /Deals/Deals/ in the URL
    marker = "/Deals/Deals/"
    idx = decoded.find(marker)
    if idx != -1:
        relative = decoded[idx + len(marker):]      # e.g. "Livano Wildwood/Model/Active/..."
        relative = relative.replace("/", os.sep)    # → Windows backslashes
        local = str(default_deals_root() / relative)
        return local

    # Fallback: just return the decoded string — caller will fail gracefully
    return decoded


# ---------------------------------------------------------------------------
# Deal folder discovery (mirrors Greenlight's pipeline._auto_resolve_deal_folder)
# ---------------------------------------------------------------------------

def resolve_deal_folder(model_file_path: str, override: str | None = None) -> Path | None:
    """
    Determine the deal folder.

    Resolution order:
      1. Explicit override path (if provided and exists).
      2. Parent directory walk from model_file_path — first directory that
         lives directly under the deals root is treated as the deal folder.
      3. Parent of model_file_path as final fallback.
    """
    if override:
        candidate = Path(override).expanduser()
        if candidate.exists() and candidate.is_dir():
            return candidate.resolve()

    # Resolve SharePoint URLs before constructing a Path object
    local_path_str = normalize_model_path(model_file_path)
    model_path = Path(local_path_str).expanduser().resolve()
    deals_root = default_deals_root().resolve()

    # Walk up from the model file; stop when the parent IS the deals root
    candidate = model_path.parent
    for _ in range(10):  # max 10 levels up
        try:
            if candidate.parent.resolve() == deals_root:
                return candidate.resolve()
        except Exception:
            pass
        if candidate == candidate.parent:
            break
        candidate = candidate.parent

    # Fallback: model file's immediate parent
    return model_path.parent.resolve()


# ---------------------------------------------------------------------------
# Spreadsheet discovery
# ---------------------------------------------------------------------------

def discover_spreadsheets(
    deal_folder: Path,
    extra_paths: list[str] | None = None,
    exclude_model: str | None = None,
) -> list[Path]:
    """
    Return all spreadsheet files in the deal folder, checking common
    underwriting sub-folders first, then widening to the whole tree.

    exclude_model — path to the sizing model itself so we don't parse it
    as an input source.
    """
    found: set[Path] = set()
    exclude_resolved = Path(exclude_model).resolve() if exclude_model else None

    def _is_sizer_model(name: str) -> bool:
        """Return True for Hillcrest HC Sizer models — these are target files, not sources."""
        nl = name.lower()
        return "hc sizer" in nl or "wip hc" in nl

    # Prioritised sub-folder scan
    for rel in DEFAULT_SPREADSHEET_RELATIVE_PATHS:
        sub = deal_folder / rel
        if not sub.is_dir():
            continue
        for ext in SPREADSHEET_EXTENSIONS:
            for item in sub.glob(f"*{ext}"):
                if (item.is_file()
                        and not item.name.startswith("~$")
                        and not _is_sizer_model(item.name)
                        and is_locally_available(item)):
                    resolved = item.resolve()
                    if exclude_resolved and resolved == exclude_resolved:
                        continue
                    found.add(resolved)

    # Full recursive scan as fallback (avoids re-adding already found)
    for ext in SPREADSHEET_EXTENSIONS:
        for item in deal_folder.rglob(f"*{ext}"):
            if (item.is_file()
                    and not item.name.startswith("~$")
                    and "_backup_" not in item.name
                    and not _is_sizer_model(item.name)
                    and is_locally_available(item)):
                resolved = item.resolve()
                if exclude_resolved and resolved == exclude_resolved:
                    continue
                found.add(resolved)

    # Explicit extra paths
    for p in (extra_paths or []):
        candidate = Path(p)
        if candidate.is_file() and candidate.suffix.lower() in SPREADSHEET_EXTENSIONS:
            found.add(candidate.resolve())

    return sorted(found)


def _is_market_report_pdf(path: Path) -> bool:
    """
    Return True for CoStar/market report PDFs that are NOT deal documents.
    These contain comp sale prices, demographic data, and other market stats
    that can confuse the AI into using stale or irrelevant dollar amounts.
    """
    name_lower = path.name.lower()
    # Name-based exclusions
    _NAME_EXCLUSIONS = {
        "demographic", "demographics", "costar", "market report",
        "rent comp", "sale comp", "sales comp", "submarket",
    }
    if any(kw in name_lower for kw in _NAME_EXCLUSIONS):
        return True
    # Folder-based exclusions — skip anything inside a "Market" or "CoStar" subfolder
    _FOLDER_EXCLUSIONS = {"market", "costar", "comp", "comps"}
    for part in path.parts:
        pl = part.lower()
        if any(kw in pl for kw in _FOLDER_EXCLUSIONS):
            return True
    return False


def discover_om_pdfs(deal_folder: Path, om_folder_override: str | None = None) -> list[Path]:
    """Return PDF files in the OM sub-folder (or anywhere in deal folder),
    excluding CoStar market reports and comp data PDFs."""
    if om_folder_override:
        om_dir = Path(om_folder_override).expanduser()
    else:
        om_dir = deal_folder / DEFAULT_OM_RELATIVE_PATH

    found: set[Path] = set()

    if om_dir.is_dir():
        for item in om_dir.rglob("*.pdf"):
            if item.is_file() and is_locally_available(item) and not _is_market_report_pdf(item):
                found.add(item.resolve())

    # If nothing in OM subfolder, search the whole deal folder for PDFs
    if not found:
        for item in deal_folder.rglob("*.pdf"):
            if item.is_file() and is_locally_available(item) and not _is_market_report_pdf(item):
                found.add(item.resolve())

    return sorted(found)


# ---------------------------------------------------------------------------
# PDF text extraction
# ---------------------------------------------------------------------------

def extract_pdf_text(pdf_path: Path, max_pages: int = 60) -> str:
    """
    Extract concatenated text from a PDF.  Returns an empty string if pypdf
    is unavailable or the file cannot be read.
    """
    try:
        from pypdf import PdfReader  # type: ignore
    except ImportError:
        return ""

    try:
        reader = PdfReader(str(pdf_path))
    except Exception:
        return ""

    pages: list[str] = []
    for i, page in enumerate(reader.pages):
        if i >= max_pages:
            break
        try:
            text = page.extract_text() or ""
        except Exception:
            text = ""
        pages.append(text)
    return "\n".join(pages)


def extract_pdf_text_pages(
    pdf_path: Path, max_pages: int = 60
) -> list[tuple[int, str]]:
    """
    Return [(page_number_1_based, text), ...] for up to max_pages pages.
    Useful for attaching page-level provenance to extracted snippets.
    """
    try:
        from pypdf import PdfReader  # type: ignore
    except ImportError:
        return []

    try:
        reader = PdfReader(str(pdf_path))
    except Exception:
        return []

    result: list[tuple[int, str]] = []
    for i, page in enumerate(reader.pages):
        if i >= max_pages:
            break
        try:
            text = page.extract_text() or ""
        except Exception:
            text = ""
        result.append((i + 1, text))
    return result


# ---------------------------------------------------------------------------
# CSV text reading
# ---------------------------------------------------------------------------

def read_csv_text(path: Path) -> str:
    """Read a CSV as plain text (for keyword scanning)."""
    try:
        return path.read_text(encoding="utf-8", errors="replace")
    except Exception:
        return ""
