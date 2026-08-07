"""
processor.py — Main orchestration pipeline.
Routes to green-cell or spanish-tab processor based on SOP strategy.
Fixed: recursion limit, ZIP download for all types, report generation for all types.
"""

import os
import sys
import time
import zipfile
import io
import logging
from datetime import datetime
from typing import Optional

# Fix Issue 8: increase recursion limit for deeply nested DOCX files
sys.setrecursionlimit(5000)

from sop_loader import load_sop, SOPProfile
from parser_engine import parse_document
from rules_engine import ProcessingState, classify_paragraph
from run_mapper import RunMapper
from replacement_engine import (
    process_paragraph_value, get_inline_bracket_value_start,
    remove_existing_highlights,
)
from highlighter import highlight_paragraph_value, highlight_full_paragraph
from verification_report_engine import VerificationReportEngine
from models import CellNode

logger = logging.getLogger(__name__)

from config import OUTPUTS_DIR, LOGS_DIR, BASE_DIR
REPORTS_DIR = os.path.join(OUTPUTS_DIR, "reports")

for d in [OUTPUTS_DIR, REPORTS_DIR, LOGS_DIR,
          os.path.join(OUTPUTS_DIR, "processed_docs")]:
    os.makedirs(d, exist_ok=True)


class Progress:
    def __init__(self, on_progress=None, on_log=None):
        self.on_progress = on_progress or (lambda **kw: None)
        self.on_log      = on_log      or (lambda msg: None)
    def update(self, **kwargs): self.on_progress(**kwargs)
    def log(self, msg):
        logger.info(msg)
        self.on_log(msg)


def _setup_file_logger(filename: str) -> str:
    ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = os.path.splitext(os.path.basename(filename))[0]
    path = os.path.join(LOGS_DIR, f"run_{base}_{ts}.txt")
    fh   = logging.FileHandler(path, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    logging.getLogger().addHandler(fh)
    return path


def process_document(
    input_path: str,
    sop_name: str,
    progress: Optional[Progress] = None,
    glossary=None,
    activity_type: str = "EHM",
) -> dict:
    if progress is None:
        progress = Progress()

    log_path   = _setup_file_logger(input_path)
    start_time = time.time()

    stats = {
        "tables_processed": 0,
        "cells_processed": 0,
        "cells_skipped_non_green": 0,
        "cells_highlighted": 0,
        "paragraphs_processed": 0,
        "highlights_applied": 0,
        "replacements_made": 0,
        "warnings": 0,
    }

    try:
        sop = load_sop(sop_name)
        if not sop.is_active():
            return {"success": False, "output_path": None, "report_path": None,
                    "log_path": log_path, "stats": stats,
                    "error": f"'{sop_name}' is Coming Soon."}

        progress.log(f"SOP: {sop.name} v{sop.version} | strategy: {sop.detection_strategy}")

        if sop.detection_strategy == "spanish_tab":
            return _run_spanish_tab(
                input_path, sop, glossary, stats, progress,
                log_path, start_time, activity_type,
            )
        else:
            return _run_green_cells(
                input_path, sop, glossary, stats, progress,
                log_path, start_time, activity_type,
            )

    except Exception as e:
        logger.exception(f"Processing failed: {e}")
        return {"success": False, "output_path": None, "report_path": None,
                "log_path": log_path, "stats": stats, "error": str(e)}


# ── Spanish-tab path ──────────────────────────────────────────────────────────

def _run_spanish_tab(input_path, sop, glossary, stats, progress,
                      log_path, start_time, activity_type):
    from spanish_tab_processor import process_spanish_tab_document

    if glossary is None:
        return {"success": False, "output_path": None, "report_path": None,
                "log_path": log_path, "stats": stats,
                "error": "Glossary required for this SOP. Please load a glossary first."}

    report = VerificationReportEngine()
    report.set_metadata(
        file_name=os.path.basename(input_path),
        activity_type=activity_type,
        label_template=sop.name,
    )

    progress.log(f"Parsing: {os.path.basename(input_path)}")
    doc, report = process_spanish_tab_document(
        input_path=input_path, sop=sop, glossary=glossary,
        stats=stats, progress=progress, report=report,
    )

    base     = os.path.splitext(os.path.basename(input_path))[0]
    out_path = os.path.join(OUTPUTS_DIR, f"{base}_highlighted.docx")
    doc.save(out_path)

    # Issue 6 fix: generate report for all SOP types
    report_path = report.generate()

    elapsed = round(time.time() - start_time, 2)
    progress.log(f"Done in {elapsed}s | {stats['highlights_applied']} highlights")

    return {"success": True, "output_path": out_path, "report_path": report_path,
            "log_path": log_path, "stats": stats, "error": None}


# ── Green-cells path (V2 Manuscript, Unit Intro/Wrapup) ──────────────────────

def _run_green_cells(input_path, sop, glossary, stats, progress,
                      log_path, start_time, activity_type):
    report_engine = VerificationReportEngine()
    occurrence_tracker = {}
    mode = "glossary_audit" if glossary is not None else "highlight_only"
    progress.log(f"Mode: {mode}")

    report_engine.set_metadata(
        file_name=os.path.basename(input_path),
        activity_type=activity_type,
        label_template=sop.name,
    )

    progress.log(f"Parsing: {os.path.basename(input_path)}")
    doc_model, doc_obj = parse_document(input_path, sop.green_shades)
    progress.log(f"Parsed {len(doc_model.tables)} tables.")

    for table_node in doc_model.tables:
        stats["tables_processed"] += 1
        progress.update(
            table=table_node.table_idx, row=0,
            cells=stats["cells_processed"],
            highlights=stats["highlights_applied"],
            elapsed=round(time.time() - start_time, 1),
        )

        for row_node in table_node.rows:
            for cell_node in row_node.cells:
                stats["cells_processed"] += 1

                if sop.detection_strategy == "green_cells" and not cell_node.is_green:
                    stats["cells_skipped_non_green"] += 1
                    continue

                if mode == "glossary_audit":
                    n, r = _process_cell_glossary(
                        cell_node, sop, glossary,
                        report_engine, occurrence_tracker, stats, progress,
                    )
                else:
                    n = _process_cell_highlight(cell_node, sop, stats, progress)
                    r = 0

                if n > 0:
                    stats["cells_highlighted"] += 1
                stats["replacements_made"] += r

    base     = os.path.splitext(os.path.basename(input_path))[0]
    out_path = os.path.join(OUTPUTS_DIR, f"{base}_highlighted.docx")
    doc_obj.save(out_path)

    report_path = None
    if mode == "glossary_audit":
        report_path = report_engine.generate()
        progress.log(f"Report: {os.path.basename(report_path)}")

    elapsed = round(time.time() - start_time, 2)
    progress.log(
        f"Done in {elapsed}s | {stats['highlights_applied']} highlights | "
        f"{stats['replacements_made']} replacements"
    )

    return {"success": True, "output_path": out_path, "report_path": report_path,
            "log_path": log_path, "stats": stats, "error": None}


def _process_cell_highlight(cell_node: CellNode, sop: SOPProfile,
                             stats: dict, progress: Progress) -> int:
    state = ProcessingState(
        current_table=cell_node.row_idx,
        current_row=cell_node.row_idx,
        current_col=cell_node.col_idx,
    )
    count = 0
    for para_node in cell_node.paragraphs:
        stats["paragraphs_processed"] += 1
        para_ref = para_node.paragraph_ref
        if para_ref is None: continue
        decision = classify_paragraph(para_node, state, sop)
        if decision.action == "highlight_value":
            n = highlight_paragraph_value(
                para_ref, value_start=decision.value_start,
                highlight_color=sop.highlight_color, label=decision.label or "",
            )
            stats["highlights_applied"] += n; count += n
        elif decision.action in ("continue_multiline", "highlight_full"):
            n = highlight_full_paragraph(para_ref, highlight_color=sop.highlight_color)
            stats["highlights_applied"] += n; count += n
    return count


def _process_cell_glossary(
    cell_node: CellNode, sop: SOPProfile, glossary,
    report_engine: VerificationReportEngine,
    occurrence_tracker: dict, stats: dict, progress: Progress,
) -> tuple:
    state = ProcessingState(
        current_table=cell_node.row_idx,
        current_row=cell_node.row_idx,
        current_col=cell_node.col_idx,
    )
    hl_count = 0
    rp_count = 0

    for para_node in cell_node.paragraphs:
        stats["paragraphs_processed"] += 1
        para_ref = para_node.paragraph_ref
        if para_ref is None: continue

        decision = classify_paragraph(para_node, state, sop)
        if decision.action not in ("highlight_value","continue_multiline","highlight_full"):
            continue

        label = decision.label or ""
        occurrence_tracker[label] = occurrence_tracker.get(label, 0) + 1
        occ = occurrence_tracker[label]

        if decision.action == "highlight_value":
            value_start = decision.value_start
        else:
            value_start = get_inline_bracket_value_start(para_node.full_text())

        result = process_paragraph_value(
            para_ref, value_start=value_start, glossary=glossary, label=label,
        )

        n = len(result.yellow_ranges) + len(result.cyan_ranges)
        hl_count += n; rp_count += len(result.replacements)
        stats["highlights_applied"] += n

        report_engine.add_from_result(result, section="", occurrence=occ)

        if result.replacements:
            progress.log(
                f"  [{label}] occ={occ}: {len(result.replacements)} replacements "
                f"({'FULL' if result.is_fully_translated else 'PARTIAL'})"
            )

    return hl_count, rp_count
