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
import time
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any

from deal_data.ai_resolver import ai_resolve_fields
from deal_data.constants import default_deals_root, default_mapping_path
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
            email_candidates = extract_from_emails(
                deal_name=email_deal_name,
                model_name=request.model_file_path,
                field_config=field_config,
                folder_name=request.email_folder_name,
                max_items=500,
                max_results=request.email_max_results,
                extra_keywords=request.email_keywords,
            )
            logger.info(f"    -> {len(email_candidates)} candidates")
            all_candidates.extend(email_candidates)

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
