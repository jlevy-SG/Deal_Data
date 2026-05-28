from __future__ import annotations

"""
pipeline.py — Main orchestration for Deal_Data.

Stages:
  1. load_mapping      — Read cell mapping JSON
  2. discover          — Resolve deal folder; find spreadsheets, OMs
  3. extract           — Run enabled extractors (spreadsheet → OM → email)
  4. resolve           — Merge candidates, apply priority, flag conflicts
  5. write             — Commit values to model .xlsm
  6. export            — Write results JSON + conflicts JSON to run folder
"""

import os
import re
import time
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any

from deal_data.ai_resolver import ai_resolve_fields, _parse_su_table, extract_su_from_images
from deal_data.constants import default_deals_root, default_mapping_path, KNOWN_BROKERAGES, OWN_COMPANY_NAMES
from deal_data.extractors.email_extractor import extract_from_emails
from deal_data.extractors.om_extractor import extract_from_oms
from deal_data.extractors.spreadsheet import extract_from_spreadsheets
from deal_data.ingest import (
    discover_om_pdfs,
    discover_spreadsheets,
    normalize_model_path,
    resolve_deal_folder,
)
from deal_data.io_utils import read_json, write_json
from deal_data.logging_utils import close_logger, setup_logger
from deal_data.resolver import resolve_fields
from deal_data.schemas import DealDataRequest, DealDataResult, ExtractedField
from deal_data.writer import build_cell_plan


# ---------------------------------------------------------------------------
# Run folder
# ---------------------------------------------------------------------------

def _run_folder(base_dir: Path, run_id: str) -> Path:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    folder = base_dir / "runs" / f"{ts}_{run_id}"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


# ---------------------------------------------------------------------------
# Main pipeline entry point
# ---------------------------------------------------------------------------

def run_pipeline(request_path: str | Path) -> DealDataResult:
    """
    Load a DealDataRequest JSON from disk and execute the full extraction
    + write pipeline.  Returns a DealDataResult.
    """
    base_dir = Path(__file__).resolve().parent.parent

    # ---- Load request ----
    req_path = Path(request_path)
    raw_request = read_json(req_path)
    request = DealDataRequest.from_dict(raw_request)

    # Resolve SharePoint/OneDrive URL to local path before anything else
    request.model_file_path = normalize_model_path(request.model_file_path)

    if not request.run_id:
        request.run_id = str(uuid.uuid4())[:8]

    run_dir = _run_folder(base_dir, request.run_id)
    logger = setup_logger(
        f"deal_data.{request.run_id}",
        log_path=run_dir / "deal_data.log",
    )

    result = DealDataResult(
        run_id=request.run_id,
        deal_id=request.deal_id,
        model_file_path=request.model_file_path,
        status="failed",
    )

    stage_start = time.time()

    try:
        # ---- Stage 1: Load mapping ----
        logger.info("[1/6] Loading field mapping...")
        mapping_path = (
            Path(request.mapping_file_path)
            if request.mapping_file_path
            else default_mapping_path(base_dir)
        )
        mapping = read_json(mapping_path)
        target_sheet: str = mapping.get("target_sheet", "Sum. Pg")
        field_config: dict[str, dict] = {}
        for group in ("identity_fields", "capital_stack_fields", "transaction_cost_fields"):
            field_config.update(mapping.get(group, {}))
        result.stage_timings["load_mapping"] = round(time.time() - stage_start, 3)

        # ---- Stage 2: Discover sources ----
        t = time.time()
        logger.info("[2/6] Discovering deal folder and source files...")
        deal_folder = resolve_deal_folder(
            model_file_path=request.model_file_path,
            override=request.deal_folder_path,
        )
        logger.info(f"  Deal folder: {deal_folder}")

        spreadsheet_paths: list[Path] = []
        if request.run_spreadsheet and deal_folder:
            spreadsheet_paths = discover_spreadsheets(
                deal_folder=deal_folder,
                extra_paths=request.spreadsheet_paths or [],
                exclude_model=request.model_file_path,
            )
            logger.info(f"  Spreadsheets found: {len(spreadsheet_paths)}")

        om_paths: list[Path] = []
        if request.run_om and deal_folder:
            om_paths = discover_om_pdfs(
                deal_folder=deal_folder,
                om_folder_override=request.om_folder_path,
            )
            logger.info(f"  OM PDFs found: {len(om_paths)}")

        result.stage_timings["discover"] = round(time.time() - t, 3)

        # ---- Stage 3: Extract ----
        t = time.time()
        logger.info("[3/6] Running extractors...")
        all_candidates: list[dict[str, Any]] = []

        if request.run_spreadsheet and spreadsheet_paths:
            logger.info(f"  Extracting from {len(spreadsheet_paths)} spreadsheet(s)...")
            ss_candidates = extract_from_spreadsheets(spreadsheet_paths, field_config)
            logger.info(f"    -> {len(ss_candidates)} candidates")
            all_candidates.extend(ss_candidates)

        if request.run_om and om_paths:
            logger.info(f"  Extracting from {len(om_paths)} OM PDF(s)...")
            om_candidates = extract_from_oms(
                om_paths,
                field_config,
                openai_model=request.openai_model,
            )
            logger.info(f"    -> {len(om_candidates)} candidates")
            all_candidates.extend(om_candidates)

        if request.run_email:
            logger.info("  Extracting from Outlook emails...")
            # Use the deal folder name (e.g. "Atria at Crabtree Valley") rather
            # than the raw deal_id (full model filename) so the subject-match
            # score isn't diluted by tokens like "WIP HC Sizer model 02 24 2026".
            email_deal_name = deal_folder.name if deal_folder else request.deal_id
            email_candidates, email_bodies, email_images = extract_from_emails(
                deal_name=email_deal_name,
                model_name=request.model_file_path,
                field_config=field_config,
                folder_name=request.email_folder_name,
                max_items=500,
                max_results=request.email_max_results,
                extra_keywords=request.email_keywords,
            )
            logger.info(f"    -> {len(email_candidates)} candidates, {len(email_bodies)} email bodies, {len(email_images)} images")
            all_candidates.extend(email_candidates)

            # ---- Vision OCR: extract S&U data from email images ----
            vision_ocr_blocks: list[str] = []
            if email_images:
                logger.info(f"  Running vision OCR on {len(email_images)} email image(s)...")
                try:
                    raw_vision = extract_su_from_images(
                        images=email_images,
                    )
                    # Deduplicate — same image from forwarded/replied emails
                    seen_vision: set[str] = set()
                    for vb in raw_vision:
                        if vb not in seen_vision:
                            seen_vision.add(vb)
                            vision_ocr_blocks.append(vb)
                    if vision_ocr_blocks:
                        logger.info(f"    -> Extracted S&U data from {len(vision_ocr_blocks)} image(s)")
                    else:
                        logger.info("    -> No S&U data found in email images")
                except (Exception, KeyboardInterrupt) as exc:
                    logger.warning(f"    -> Vision OCR failed (non-fatal): {exc}")
                    vision_ocr_blocks = []
        else:
            email_bodies = []
            email_images = []
            vision_ocr_blocks = []

        result.stage_timings["extract"] = round(time.time() - t, 3)

        # ---- Strip spreadsheet/OM candidates for email_only fields ----
        email_only_keys = {fk for fk, cfg in field_config.items() if cfg.get("email_only")}
        if email_only_keys:
            before = len(all_candidates)
            all_candidates = [
                c for c in all_candidates
                if not (c.get("field_key") in email_only_keys
                        and c.get("source") in ("spreadsheet", "om"))
            ]
            dropped = before - len(all_candidates)
            if dropped:
                logger.info(f"  Dropped {dropped} non-email candidate(s) for email_only fields")

        # ---- Stage 4: Resolve ----
        t = time.time()
        logger.info("[4/6] Resolving fields...")

        resolved_fields: list
        if request.use_ai_resolver:
            logger.info("  Using AI resolver (gpt-4o-mini)...")
            resolved_fields, ai_error = ai_resolve_fields(
                candidates=all_candidates,
                field_config=field_config,
                spreadsheet_paths=spreadsheet_paths,
                om_paths=om_paths,
                openai_model=request.openai_model,
                email_bodies=email_bodies,
                vision_ocr_blocks=vision_ocr_blocks,
            )
            if ai_error:
                logger.warning(f"  AI resolver unavailable: {ai_error}")
                logger.info("  Falling back to rule-based resolver...")
                resolved_fields = resolve_fields(all_candidates, field_config)
            else:
                n_found = sum(1 for f in resolved_fields if f.value is not None)
                logger.info(f"  AI resolved {n_found}/{len(resolved_fields)} fields")
        else:
            logger.info("  Using rule-based resolver...")
            resolved_fields = resolve_fields(all_candidates, field_config)

        # ---- Post-process: strip duplicate initial/future values ----
        # If the AI placed the same dollar amount in both _initial and _future
        # for the same row, the _future is almost always wrong (AI double-copied).
        _initial_future_pairs = [
            (fk, fk.replace("_initial", "_future"))
            for fk in field_config
            if fk.endswith("_initial") and fk.replace("_initial", "_future") in field_config
        ]
        field_value_map = {f.field_key: f for f in resolved_fields}
        for init_key, fut_key in _initial_future_pairs:
            init_field = field_value_map.get(init_key)
            fut_field  = field_value_map.get(fut_key)
            if (init_field and fut_field
                    and init_field.value is not None
                    and init_field.value == fut_field.value):
                fut_field.value = None
                fut_field.confidence = 0.0
                logger.info(f"  Nulled duplicate {fut_key} (same value as {init_key}: {init_field.value})")

        # ---- Post-process: enforce parsed S&U values from spreadsheets ----
        # When we can parse the S&U table directly, use those values instead
        # of the AI's (prevents hallucinated items, OM/spreadsheet mixing, etc.)
        _all_parsed_su: list[dict] = []
        for _sp in spreadsheet_paths:
            _parsed = _parse_su_table(_sp)
            if _parsed:
                _all_parsed_su.extend(_parsed)

        if _all_parsed_su:
            _uses_totals: dict[str, float] = {}
            _uses_labels: dict[str, str] = {}
            for _row in _all_parsed_su:
                if _row.get("section") != "uses":
                    continue
                _pfx = _row.get("field_prefix")
                if not _pfx:
                    continue
                _uses_totals[_pfx] = _uses_totals.get(_pfx, 0) + _row["value"]
                if _pfx not in _uses_labels:
                    _uses_labels[_pfx] = _row["label"]

            if _uses_totals:
                logger.info(
                    f"  Parsed S&U totals: "
                    f"{ {k: f'${v:,.0f}' for k, v in _uses_totals.items()} }"
                )
                _SU_PREFIXES = ("purchase", "architecture", "capex",
                                "estimated", "closing", "title", "sofr_cap")

                for _pfx in _SU_PREFIXES:
                    _ik = f"{_pfx}_initial"
                    _if = field_value_map.get(_ik)
                    if _if is None:
                        continue
                    if _pfx in _uses_totals:
                        _val = _uses_totals[_pfx]
                        _val = int(_val) if _val == int(_val) else _val
                        if _if.value != _val:
                            logger.info(
                                f"  S&U override {_ik}: "
                                f"{_if.value} -> {_val:,}"
                            )
                        _if.value = _val
                        _if.source = "parsed_su"
                        _if.confidence = 0.95
                    else:
                        if _if.value is not None:
                            logger.info(
                                f"  S&U null {_ik}: was {_if.value} "
                                f"(not in parsed S&U)"
                            )
                        _if.value = None
                        _if.confidence = 0.0

                # Set Uses row labels from parsed S&U
                _FIXED_LABELS = {"closing": "Closing & Financing"}
                for _pfx in _SU_PREFIXES:
                    if _pfx == "purchase":
                        continue  # purchase_label handled separately below
                    _lk = f"{_pfx}_label"
                    _lf = field_value_map.get(_lk)
                    if _lf is None:
                        continue
                    if _pfx in _uses_totals:
                        _fixed = _FIXED_LABELS.get(_pfx)
                        if _fixed:
                            _lf.value = _fixed
                        elif _pfx in _uses_labels:
                            _lf.value = (
                                _uses_labels[_pfx]
                                .split("(")[0].rstrip("* ").strip()
                            )
                        _lf.source = "parsed_su"
                        _lf.confidence = 0.95
                    else:
                        _lf.value = None
                        _lf.confidence = 0.0

        # ---- Post-process: Refinance → null purchase_future ----
        _lp = field_value_map.get("loan_purpose")
        if _lp and str(_lp.value or "").strip().lower() == "refinance":
            _pf = field_value_map.get("purchase_future")
            if _pf and _pf.value is not None:
                logger.info(
                    f"  Nulled purchase_future ({_pf.value}) — "
                    f"Refinance has no future purchase component"
                )
                _pf.value = None
                _pf.confidence = 0.0

        # ---- Post-process: Refinance → reject purchase_initial if from wrong source ----
        # For refinance deals, "Purchase Price" / "Acquisition Price" in spreadsheets
        # refers to the ORIGINAL acquisition cost, not the current S&U amount.  Only
        # "Existing Debt/Mortgage/Loan Payoff" labels are valid for purchase_initial.
        if _lp and str(_lp.value or "").strip().lower() == "refinance":
            _pi = field_value_map.get("purchase_initial")
            if _pi and _pi.value is not None and _pi.source in ("ai", "spreadsheet"):
                # Check if ANY email or spreadsheet candidate had an existing-debt label
                _REFI_PURCHASE_LABELS = (
                    "existing debt", "existing loan", "existing mortgage",
                    "loan payoff", "payoff amount", "outstanding balance",
                    "current balance", "current debt",
                )
                _BAD_LABELS = ("purchase price", "acquisition price", "land acquisition", "sale price")
                _MIN_MEANINGFUL_VALUE = 10_000  # ignore trivial/zero values
                _has_existing_debt_cand = any(
                    c.get("field_key") == "purchase_initial"
                    and any(lbl in str(c.get("raw_snippet", "")).lower() for lbl in _REFI_PURCHASE_LABELS)
                    for c in all_candidates
                )

                # Also check vision OCR blocks — if they contain existing-debt
                # keywords like "Loan Payoff" or "Existing Debt", the AI's value
                # is trustworthy (came from the image S&U, not bad spreadsheet labels)
                _vision_has_debt = any(
                    any(kw in vb.lower() for kw in _REFI_PURCHASE_LABELS)
                    for vb in vision_ocr_blocks
                ) if vision_ocr_blocks else False

                if _has_existing_debt_cand or _vision_has_debt:
                    logger.info(
                        f"  Keeping purchase_initial={_pi.value!r} — valid existing-debt source found"
                        f" (regex_cand={_has_existing_debt_cand}, vision={_vision_has_debt})"
                    )
                else:
                    # Among meaningful (>$10K) spreadsheet candidates, check if ALL are from bad labels
                    _meaningful_ss_cands = [
                        c for c in all_candidates
                        if c.get("field_key") == "purchase_initial"
                        and c.get("source") == "spreadsheet"
                        and c.get("value") is not None
                        and isinstance(c.get("value"), (int, float))
                        and abs(c["value"]) >= _MIN_MEANINGFUL_VALUE
                    ]
                    _all_pi_from_bad_labels = (
                        len(_meaningful_ss_cands) > 0
                        and all(
                            any(lbl in str(c.get("raw_snippet", "")).lower() for lbl in _BAD_LABELS)
                            for c in _meaningful_ss_cands
                        )
                    )
                    if _all_pi_from_bad_labels:
                        logger.info(
                            f"  Nulled purchase_initial={_pi.value!r} — Refinance deal "
                            f"but all candidates sourced from 'Purchase Price'/'Acquisition Price' "
                            f"labels (original acquisition, not existing debt)"
                        )
                        _pi.value = None
                        _pi.confidence = 0.0

        # ---- Post-process: never write other_initial / other_future (G20/H20) ----
        for _ok in ("other_initial", "other_future"):
            _of = field_value_map.get(_ok)
            if _of and _of.value is not None:
                logger.info(f"  Nulled {_ok} ({_of.value}) — G20/H20 not in scope")
                _of.value = None
                _of.confidence = 0.0

        # ---- Post-process: reject own-company names misidentified as sponsor ----
        sponsor_field = field_value_map.get("sponsor")
        source_field = field_value_map.get("source")
        source_type_field = field_value_map.get("source_type")
        if sponsor_field and sponsor_field.value:
            sponsor_lower = str(sponsor_field.value).lower()
            for own_name in OWN_COMPANY_NAMES:
                if own_name.lower() in sponsor_lower:
                    logger.info(
                        f"  Cleared sponsor '{sponsor_field.value}' — own company name"
                    )
                    sponsor_field.value = None
                    sponsor_field.confidence = 0.0
                    break

        # ---- Post-process: detect brokerage names misidentified as sponsor ----
        if sponsor_field and sponsor_field.value:
            sponsor_lower = str(sponsor_field.value).lower()
            for broker_name in KNOWN_BROKERAGES:
                if broker_name.lower() in sponsor_lower:
                    if source_field and (
                        source_field.value is None
                        or source_field.confidence < sponsor_field.confidence
                    ):
                        source_field.value = sponsor_field.value
                        source_field.source = sponsor_field.source
                        source_field.confidence = sponsor_field.confidence
                    if source_type_field:
                        source_type_field.value = "Broker"
                    logger.info(
                        f"  Moved brokerage '{sponsor_field.value}' from sponsor to source"
                    )
                    sponsor_field.value = None
                    sponsor_field.confidence = 0.0
                    break

        # Also ensure source_type = "Broker" when source is a known brokerage
        if source_field and source_field.value:
            source_lower = str(source_field.value).lower()
            for broker_name in KNOWN_BROKERAGES:
                if broker_name.lower() in source_lower:
                    if source_type_field and source_type_field.value != "Broker":
                        source_type_field.value = "Broker"
                        logger.info(
                            f"  Set source_type='Broker' — source '{source_field.value}' is a known brokerage"
                        )
                    break

        # ---- Post-process: email takes priority for benchmark_index, loan_type ----
        # These fields are most reliably sourced from broker/lender emails.
        _EMAIL_PRIORITY_FIELDS = ("benchmark_index", "loan_type")
        for _epf_key in _EMAIL_PRIORITY_FIELDS:
            _epf = field_value_map.get(_epf_key)
            if _epf and _epf.value is not None and _epf.source not in ("email", "default", "rule"):
                # Check if there's an email candidate that disagrees
                _email_cands = [
                    c for c in all_candidates
                    if c.get("field_key") == _epf_key and c.get("source") == "email"
                ]
                if _email_cands:
                    _best_email = max(_email_cands, key=lambda c: c.get("confidence", 0))
                    if str(_best_email["value"]).strip().lower() != str(_epf.value).strip().lower():
                        logger.info(
                            f"  Email override {_epf_key}: {_epf.value!r} ({_epf.source}) "
                            f"-> {_best_email['value']!r} (email)"
                        )
                        _epf.value = _best_email["value"]
                        _epf.source = "email"
                        _epf.confidence = _best_email.get("confidence", 0.80)

        # ---- Post-process: SOFR + rate → enforce Floating ----
        # If any email candidate mentions SOFR + spread, the loan is floating
        _sofr_plus_cands = [
            c for c in all_candidates
            if c.get("field_key") in ("senior_loan_rate", "benchmark_index", "loan_type")
            and c.get("source") == "email"
            and "sofr" in str(c.get("raw_snippet", "")).lower()
        ]
        if _sofr_plus_cands:
            _lt = field_value_map.get("loan_type")
            if _lt and str(_lt.value or "").strip().lower() != "floating":
                logger.info(
                    f"  Overriding loan_type={_lt.value!r} -> 'Floating' "
                    f"(SOFR reference found in email)"
                )
                _lt.value = "Floating"
                _lt.source = "rule"
                _lt.confidence = 0.95
            _bi = field_value_map.get("benchmark_index")
            if _bi and _bi.value is None:
                _bi.value = "1M Term SOFR"
                _bi.source = "rule"
                _bi.confidence = 0.90
                logger.info(f"  Set benchmark_index='1M Term SOFR' (SOFR reference in email)")

        # ---- Post-process: validate term_yr (max 7 years) ----
        _term = field_value_map.get("term_yr")
        if _term and _term.value is not None:
            try:
                # Parse something like "3+1+1" → base term = 3
                _term_str = str(_term.value).strip()
                _base_parts = re.split(r"[+\-\s]+", _term_str)
                _base_term = int(_base_parts[0]) if _base_parts else 0
                if _base_term > 7:
                    logger.info(
                        f"  Rejecting term_yr={_term.value!r} (base term {_base_term} > 7yr) "
                        f"— will fall through to default"
                    )
                    _term.value = None
                    _term.confidence = 0.0
            except (ValueError, TypeError):
                pass  # Non-numeric term — leave as-is for AI to handle

        # ---- Post-process: apply defaults for commonly-missing fields ----
        # These defaults are conservative CRE bridge-loan assumptions.
        # They are only applied when extraction found NO value at all.
        _FIELD_DEFAULTS: dict[str, tuple[Any, str]] = {
            "term_yr":          ("3",             "default"),
            "benchmark_index":  ("1M Term SOFR",  "default"),
            "loan_type":        ("Floating",      "default"),
            "senior_loan_rate": (3.25,            "default"),
        }
        for _dk, (_dval, _dsrc) in _FIELD_DEFAULTS.items():
            _dfield = field_value_map.get(_dk)
            if _dfield and _dfield.value is None:
                _dfield.value = _dval
                _dfield.source = _dsrc
                _dfield.confidence = 0.50
                logger.info(f"  Applied default {_dk}={_dval!r} (no value found in any source)")

        # ---- Post-process: set purchase_label from loan_purpose if AI didn't ----
        loan_purpose_field = field_value_map.get("loan_purpose")
        purchase_label_field = field_value_map.get("purchase_label")
        if purchase_label_field and purchase_label_field.value is None:
            if loan_purpose_field and loan_purpose_field.value:
                if str(loan_purpose_field.value).strip().lower() == "refinance":
                    purchase_label_field.value = "Existing Debt"
                else:
                    purchase_label_field.value = "Purchase Price"
                purchase_label_field.source = "rule"
                purchase_label_field.confidence = 1.0
                logger.info(
                    f"  Set purchase_label='{purchase_label_field.value}' from "
                    f"loan_purpose='{loan_purpose_field.value}'"
                )

        conflicts = [f for f in resolved_fields if f.has_conflict]
        result.fields = resolved_fields
        result.conflicts = conflicts
        if conflicts:
            logger.warning(f"  {len(conflicts)} conflict(s) flagged:")
            for cf in conflicts:
                logger.warning(
                    f"    {cf.cell} ({cf.field_key}): "
                    f"winner={cf.source}  value={cf.value!r}  "
                    f"conflicts={[c['source']+':'+repr(c['value']) for c in cf.conflict_details]}"
                )
        result.stage_timings["resolve"] = round(time.time() - t, 3)

        # ---- Stage 5: Write cell plan (VBA applies it; Python never opens .xlsm) ----
        t = time.time()
        logger.info("[5/6] Building cell plan for VBA to apply...")
        model_path = Path(request.model_file_path)
        logger.info(f"  Model path: {model_path}")

        # Determine where to write the results file
        import tempfile
        if request.results_file:
            results_file = Path(request.results_file)
        else:
            results_file = Path(tempfile.gettempdir()) / f"dd_results_{request.run_id}.json"
        logger.info(f"  Cell plan -> {results_file}")

        write_result = build_cell_plan(
            model_path=model_path,
            fields=resolved_fields,
            target_sheet=target_sheet,
            results_file=results_file,
            overwrite_existing=True,  # always overwrite — no control sheet needed
        )
        result.cells_written = write_result.get("cells_written", [])
        result.cells_skipped = write_result.get("cells_skipped", [])

        if write_result.get("error"):
            result.errors.append(write_result["error"])
            logger.error(f"  Cell plan error: {write_result['error']}")
        else:
            logger.info(
                f"  Planned: {len(result.cells_written)}  "
                f"Skipped: {len(result.cells_skipped)}  "
                f"Conflicts: {len(write_result.get('conflicts_flagged', []))}"
            )

        result.stage_timings["write"] = round(time.time() - t, 3)

        # ---- Stage 6: Export ----
        t = time.time()
        logger.info("[6/6] Writing run outputs...")
        write_json(run_dir / "result.json", result.as_dict())
        if conflicts:
            write_json(
                run_dir / "conflicts.json",
                [cf.as_dict() for cf in conflicts],
            )
            logger.warning(
                f"  Conflicts written -> {run_dir / 'conflicts.json'}"
            )

        result.stage_timings["export"] = round(time.time() - t, 3)

        # ---- Final status ----
        if result.errors:
            result.status = "partial"
        else:
            result.status = "success"

        logger.info(
            f"Pipeline complete. Status={result.status}  "
            f"Total={round(time.time() - stage_start, 1)}s"
        )

    except Exception as exc:
        result.errors.append(f"Unhandled pipeline error: {exc}")
        result.status = "failed"
        logger.exception(f"Pipeline failed: {exc}")

    finally:
        # Re-write final result with updated status
        try:
            write_json(run_dir / "result.json", result.as_dict())
        except Exception:
            pass
        close_logger(logger)

    return result
