#!/usr/bin/env python
"""
Deal_Data.py — CLI entry point.

Usage:
    python Deal_Data.py --request <path_to_request.json> [--project-tag TAG]

The script:
  1. Optionally loads a project-scoped OPENAI_API_KEY from the Windows
     Credential Store (same bootstrap pattern as Greenlight_Memo).
  2. Delegates entirely to deal_data.pipeline.run_pipeline().
  3. Writes a compact summary to stdout and exits with code 0 (success)
     or 1 (failure/partial).
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path


def _load_project_key(project_tag: str) -> None:
    """Load an OPENAI_API_KEY from keyring, overwriting any placeholder env var."""
    def _looks_real(k: str) -> bool:
        if not k or len(k) < 40 or not k.startswith("sk-"):
            return False
        low = k.lower()
        return not any(bad in low for bad in ("paste", "here", "your_key", "placeholder", "example", "todo", "xxx"))

    # Only skip keyring if the env var already looks like a real key
    if _looks_real(os.getenv("OPENAI_API_KEY", "")):
        return

    try:
        import keyring  # type: ignore
        # Try the canonical service name used by this project
        key = keyring.get_password("deal_data", "openai_api_key") or ""
        if not key:
            key = keyring.get_password(f"OPENAI_{project_tag}", "api_key") or ""
        if not key:
            key = keyring.get_password("openai", "api_key") or ""
        if _looks_real(key):
            os.environ["OPENAI_API_KEY"] = key
    except Exception:
        pass  # keyring unavailable; ai_resolver will try again directly


def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="Deal_Data",
        description="Extract deal facts and populate the sizing model.",
    )
    parser.add_argument(
        "--request",
        required=True,
        metavar="PATH",
        help="Path to the JSON run request file.",
    )
    parser.add_argument(
        "--project-tag",
        default="DEAL_DATA",
        metavar="TAG",
        help="Credential Manager project tag for OPENAI_API_KEY (default: DEAL_DATA).",
    )
    parser.add_argument(
        "--require-openai",
        action="store_true",
        help="Fail immediately if OPENAI_API_KEY is not available.",
    )
    parser.add_argument(
        "--discover-emails",
        action="store_true",
        help="Diagnostic mode: scan Outlook and print near-matching emails without running the full pipeline.",
    )
    return parser.parse_args()


def _discover_emails(request_path: Path) -> int:
    """Diagnostic mode: scan Outlook and show which emails are near-matching.
    Helps debug why an email isn't being picked up by the normal pipeline."""
    import win32com.client  # type: ignore  (gives clear error if Outlook not available)

    data = json.loads(request_path.read_text(encoding="utf-8-sig"))
    deal_id    = data.get("deal_id", "")
    model_path = data.get("model_file_path", "")
    keywords   = [str(k) for k in data.get("email_keywords", [])]
    max_items  = int(data.get("email_max_results", 500))

    # Derive the deal folder name the same way the pipeline does
    # (strip WIP/model/date tokens from path stem so scoring is accurate)
    deal_folder_name = Path(model_path).parent.name if model_path else deal_id

    from deal_data.extractors.email_extractor import _normalize_key, _subject_match_score, _body_match_score, _keyword_match_score, _get_folder

    norm_deal   = _normalize_key(deal_folder_name)
    norm_model  = norm_deal
    norm_extras = [_normalize_key(k) for k in keywords if k.strip()]

    print(f"\n[discover-emails] Deal folder: '{deal_folder_name}'", flush=True)
    print(f"[discover-emails] Keywords:    {keywords or '(none — add email_keywords to request JSON)'}", flush=True)
    print(f"[discover-emails] Threshold:   showing all emails with score >= 0.15\n", flush=True)

    namespace = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    folders = _get_folder(namespace, "Inbox")

    candidates = []
    total_scanned = 0
    for folder in folders:
        try:
            items = folder.Items
            items.Sort("[ReceivedTime]", True)
        except Exception:
            continue
        seen = 0
        for item in items:
            if seen >= max_items:
                break
            seen += 1
            total_scanned += 1
            try:
                subject  = str(getattr(item, "Subject",      "") or "")
                body     = str(getattr(item, "Body",         "") or "")
                received = str(getattr(item, "ReceivedTime", "") or "")
                sender   = str(getattr(item, "SenderName",   "") or "")
            except Exception:
                continue
            if not subject.strip():
                continue

            score = _subject_match_score(subject, norm_deal, norm_model)
            if score < 0.15:
                score = max(score, _body_match_score(body, norm_deal, norm_model))
            if score < 0.15:
                score = max(score, _keyword_match_score(f"{subject}\n{body[:3000]}", norm_extras))
            if score < 0.15:
                continue

            candidates.append({
                "score": round(score, 3),
                "subject": subject[:120],
                "received": received[:20],
                "sender": sender[:40],
                "folder": folder.Name,
            })

    candidates.sort(key=lambda r: r["score"], reverse=True)
    top = candidates  # show ALL for filtering

    print(f"Scanned {total_scanned} emails across {len(folders)} folder(s). Found {len(candidates)} candidates.\n")
    if not top:
        print("  NO MATCHING EMAILS FOUND.\n")
        print("  Tips:")
        print("  1. Add 'email_keywords' to your request JSON with words from the email:")
        print('     "email_keywords": ["Northmarq", "Baymar", "Raleigh", "Rise48"]')
        print("  2. If the email is in a shared/archive mailbox, the COM API may not reach it.")
    else:
        print(f"  {'Score':>6}  {'Folder':<20}  {'Received':<20}  {'From':<30}  Subject")
        print(f"  {'-'*6}  {'-'*20}  {'-'*20}  {'-'*30}  {'-'*60}")
        for r in top:
            print(f"  {r['score']:>6.3f}  {r['folder']:<20}  {r['received']:<20}  {r['sender']:<30}  {r['subject']}")

    print("\n[discover-emails] Done.", flush=True)
    return 0


def main() -> int:
    args = _parse_args()

    # Step 1: Load API key if available
    _load_project_key(args.project_tag)

    if args.require_openai and not os.getenv("OPENAI_API_KEY", "").strip():
        print("[Deal_Data] ERROR: --require-openai set but OPENAI_API_KEY not found.", flush=True)
        return 1

    # Step 2: Validate request path
    request_path = Path(args.request)
    if not request_path.exists():
        print(f"[Deal_Data] ERROR: Request file not found: {request_path}", flush=True)
        return 1

    # Step 3: Run pipeline (or diagnostic email discovery)
    print(f"[Deal_Data] Starting pipeline \u2014 request: {request_path}", flush=True)

    if args.discover_emails:
        # Just scan Outlook and print which emails match — no pipeline run
        return _discover_emails(request_path)

    try:
        from deal_data.pipeline import run_pipeline
        result = run_pipeline(request_path)
    except Exception as exc:
        print(f"[Deal_Data] FATAL: {exc}", flush=True)
        return 1

    # Step 4: Print summary
    print("", flush=True)
    print("=" * 60, flush=True)
    print(f"  Deal_Data Run Summary", flush=True)
    print(f"  Run ID:     {result.run_id}", flush=True)
    print(f"  Deal:       {result.deal_id}", flush=True)
    print(f"  Status:     {result.status.upper()}", flush=True)
    print(f"  Written:    {len(result.cells_written)} cells", flush=True)
    print(f"  Skipped:    {len(result.cells_skipped)} cells", flush=True)
    print(f"  Conflicts:  {len(result.conflicts)} fields flagged", flush=True)
    if result.errors:
        print(f"  Errors:", flush=True)
        for err in result.errors:
            print(f"    - {err}", flush=True)
    if result.conflicts:
        print(f"  Conflicting fields:", flush=True)
        for cf in result.conflicts:
            srcs = ", ".join(
                f"{c['source']}={c['value']!r}" for c in cf.conflict_details
            )
            print(f"    {cf.cell} {cf.field_key}: winning={cf.source}/{cf.value!r}  others=[{srcs}]", flush=True)
    print("=" * 60, flush=True)

    # Emit compact JSON for VBA to parse
    summary = {
        "run_id": result.run_id,
        "status": result.status,
        "cells_written": len(result.cells_written),
        "cells_skipped": len(result.cells_skipped),
        "conflict_count": len(result.conflicts),
        "errors": result.errors,
    }
    print("DD_RESULT:" + json.dumps(summary), flush=True)

    return 0 if result.status in ("success", "partial") else 1


if __name__ == "__main__":
    sys.exit(main())
