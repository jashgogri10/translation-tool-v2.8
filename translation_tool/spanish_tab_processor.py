"""
spanish_tab_processor.py — v2.7 final
Uses doc.paragraphs and doc.tables (python-docx native) — no XML hacking,
no recursion issues, no Paragraph(el, None) calls.
"""

import re
import logging
from typing import Optional, Tuple, List

from docx import Document
from docx.oxml.ns import qn

from sop_loader import SOPProfile
from glossary_engine import GlossaryDB
from replacement_engine import process_paragraph_value
from verification_report_engine import VerificationReportEngine

logger = logging.getLogger(__name__)


# ── Helpers ───────────────────────────────────────────────────────────────────

def _get_shading(cell) -> Optional[str]:
    try:
        tcPr = cell._tc.find(qn("w:tcPr"))
        if tcPr is None: return None
        shd  = tcPr.find(qn("w:shd"))
        fill = shd.get(qn("w:fill")) if shd is not None else None
        return fill.upper() if fill else None
    except Exception: return None


def _nq(text: str) -> str:
    """Normalize smart quotes to ASCII."""
    return (text.replace('\u2019', "'").replace('\u2018', "'")
                .replace('\u201c', '"').replace('\u201d', '"')
                .replace('\u2013', '-').replace('\u2014', '-'))


def _detect_label(text: str, sop: SOPProfile) -> Optional[Tuple[str, int]]:
    all_labels = list(sop.fields.keys()) + sop.ignore_fields
    sorted_labels = sorted(all_labels, key=len, reverse=True)
    norm    = _nq(text)
    stripped = norm.lstrip()
    leading  = len(text) - len(stripped)
    for label in sorted_labels:
        m = re.match(r"^" + re.escape(_nq(label)) + r"[\s]*:[\s]*",
                     stripped, re.IGNORECASE)
        if m:
            return (label, leading + m.end())
    return None


def _is_col_label(text: str, sop: SOPProfile) -> Optional[str]:
    norm = _nq(text.strip().rstrip(":").strip())
    for field in list(sop.fields.keys()) + sop.ignore_fields:
        if norm.lower() == _nq(field).lower():
            return field
    return None


def _process_para(para, value_start: int, glossary: GlossaryDB,
                   sop: SOPProfile, label: str = "") -> int:
    result = process_paragraph_value(para, value_start, glossary, label)
    return len(result.yellow_ranges) + len(result.cyan_ranges)


def _unique_cells(row) -> list:
    seen, cells = set(), []
    for cell in row.cells:
        if id(cell._tc) in seen: continue
        seen.add(id(cell._tc))
        cells.append(cell)
    return cells


# ── EoC metadata skip list ────────────────────────────────────────────────────

_SKIP_EXACT = {
    "tab 1", "tab 2", "tab 3", "tab 4",
    "1. overview", "2. test details",
    "writer's checklist", "writer\u2019s checklist",
    "instructions", "question text", "answers", "explanations",
    "explanation", "scoring", "answer", "context", "task", "sample answer",
}

_SKIP_STARTSWITH = (
    "question id:", "question type:", "tags:", "standard(s):", "content vocab",
    "dok:", "points:", "partial score:", "partial:", "packages:",
    "objective #:", "objective text:", "source title:", "source introduction:",
    "allow students", "display scoring", "time limit:", "minutes:",
    "show students", "section label:", "lexile:", "rubric:", "form:",
    "grading items:", "top score:", "score 4:", "score 3:", "score 2:",
    "score 1:", "score 0:", "standards:", "content vocabulary:", "skill:",
    "<embed", "<display", "[alt:", "[aria:", "author(s):", "date:",
    "ehm-", "ccss.", "c3.d", ".ss.", "lexile:",
    "dropdown menu:", "use each option only once",
    "assessment id:", "description:", "title:", "grading:", "type:",
    "version:", "id:", "prompt question:", "cloze question text:",
    "option text:", "grading:", "in.ss.", "ny.ss.", "ok.ss.", "ma.ss.",
    "ga.ss.", "co.ss.", "or.ss.", "id.ss.", "oh.ss.", "ct.ss.",
)


def _is_skip(text: str) -> bool:
    t  = text.strip()
    tl = t.lower()
    if not tl: return True
    if tl in _SKIP_EXACT: return True
    if any(tl.startswith(p) for p in _SKIP_STARTSWITH): return True
    return False


# ── Find Spanish section ──────────────────────────────────────────────────────

def find_spanish_section_start_para_idx(doc: Document, sop: SOPProfile) -> int:
    """
    Returns index into doc.paragraphs of first paragraph IN the Spanish section.
    (The paragraph AFTER the 'Spanish Translation' marker.)
    """
    marker = sop.spanish_section_marker.strip().lower()
    for i, para in enumerate(doc.paragraphs):
        if marker in para.text.strip().lower():
            return i + 1   # first paragraph after the marker
    return len(doc.paragraphs)


def find_spanish_section_start_table_idx(doc: Document, sop: SOPProfile) -> int:
    """
    For Timeline: last table whose first row has the gray (999999) header.
    Returns the table index — caller adds +1 to skip the header itself.
    """
    marker       = sop.spanish_section_marker.strip().lower()
    marker_shade = sop.spanish_section_marker_shade
    last_found   = -1
    for ti, tbl in enumerate(doc.tables):
        seen = set()
        for row in tbl.rows:
            for cell in row.cells:
                if id(cell._tc) in seen: continue
                seen.add(id(cell._tc))
                shade = _get_shading(cell)
                if shade and shade.upper() == marker_shade.upper():
                    if marker in cell.text.strip().lower():
                        last_found = ti
    return last_found


# ── 2-column table processor (Timeline, Hotspot, Fun Fact) ───────────────────

def _process_two_col_table(tbl, glossary: GlossaryDB, sop: SOPProfile,
                             stats: dict, progress) -> int:
    total = 0
    for row in tbl.rows:
        cells = _unique_cells(row)
        if not cells: continue

        if len(cells) == 1:
            # Single-cell row — inline label detection
            for para in cells[0].paragraphs:
                t = para.text.strip()
                if not t: continue
                stats["paragraphs_processed"] += 1
                lr = _detect_label(para.text, sop)
                if lr:
                    label, vs = lr
                    if not sop.is_ignore_field(label) and sop.get_field_config(label):
                        if para.text[vs:].strip():
                            n = _process_para(para, vs, glossary, sop, label)
                            total += n; stats["highlights_applied"] += n
            continue

        label_cell = cells[0]
        value_cell = cells[1]
        label_text = label_cell.text.strip()
        if not label_text: continue

        # C0 = label cell, C1 = value cell
        field_name = _is_col_label(label_text, sop)
        if field_name:
            if sop.is_ignore_field(field_name): continue
            if not sop.get_field_config(field_name): continue
            for para in value_cell.paragraphs:
                vt = para.text.strip()
                if not vt: continue
                stats["paragraphs_processed"] += 1
                n = _process_para(para, 0, glossary, sop, field_name)
                total += n; stats["highlights_applied"] += n
                if n > 0:
                    progress.log(f"  [{field_name}] → {vt[:50]!r}")
        else:
            # Try inline label on label cell text
            lr = _detect_label(label_text, sop)
            if lr:
                label, vs = lr
                if not sop.is_ignore_field(label) and sop.get_field_config(label):
                    for para in label_cell.paragraphs:
                        if para.text.strip():
                            stats["paragraphs_processed"] += 1
                            n = _process_para(para, vs, glossary, sop, label)
                            total += n; stats["highlights_applied"] += n
    return total


# ── EoC body-paragraph processor ─────────────────────────────────────────────

def _process_eoc_paragraphs(paragraphs, glossary: GlossaryDB, sop: SOPProfile,
                              stats: dict, progress,
                              report: VerificationReportEngine) -> int:
    """
    Process a list of python-docx Paragraph objects (body-level paragraphs).
    Uses field-label state machine + metadata skipping.
    No XML hacking — paragraphs are real python-docx Paragraph objects.
    """
    from rules_engine import ProcessingState
    state = ProcessingState()
    total = 0
    occ   = {}

    for para in paragraphs:
        text = para.text.strip()
        if not text: continue
        stats["paragraphs_processed"] += 1

        if _is_skip(text): continue
        if sop.is_ignore_marker(text):
            state.reset_multiline(); continue

        # Field-label detection
        lr = _detect_label(para.text, sop)
        if lr:
            label, vs = lr
            label_key = label.strip()

            if sop.is_ignore_field(label_key):
                state.reset_multiline(); continue

            field_cfg = sop.get_field_config(label_key)
            if field_cfg:
                value_text = para.text[vs:]
                if field_cfg.get("multiline", False):
                    state.start_multiline(label_key)
                else:
                    state.reset_multiline()
                if value_text.strip():
                    n = _process_para(para, vs, glossary, sop, label_key)
                    total += n; stats["highlights_applied"] += n
                    if n > 0:
                        occ[label_key] = occ.get(label_key, 0) + 1
                        progress.log(f"  [{label_key}] → {value_text[:50]!r}")
            else:
                state.reset_multiline()

        elif state.inside_translation_block and state.active_multiline_field:
            n = _process_para(para, 0, glossary, sop, state.active_multiline_field)
            total += n; stats["highlights_applied"] += n

        else:
            # Orphan — translate everything not skipped
            n = _process_para(para, 0, glossary, sop)
            total += n; stats["highlights_applied"] += n

    return total


# ── Main entry point ──────────────────────────────────────────────────────────

def process_spanish_tab_document(
    input_path: str,
    sop: SOPProfile,
    glossary: GlossaryDB,
    stats: dict,
    progress,
    report: Optional[VerificationReportEngine] = None,
) -> Tuple[Document, VerificationReportEngine]:
    if report is None:
        report = VerificationReportEngine()

    doc = Document(input_path)

    if sop.spanish_section_marker_shade:
        # ── Timeline: table-based detection ──────────────────────────────────
        spanish_table_idx = find_spanish_section_start_table_idx(doc, sop)
        start_table = spanish_table_idx + 1   # skip the gray header itself
        progress.log(f"Spanish section: tables[{start_table}:] "
                     f"(total tables: {len(doc.tables)})")

        for ti in range(start_table, len(doc.tables)):
            tbl = doc.tables[ti]
            stats["tables_processed"] += 1
            n = _process_two_col_table(tbl, glossary, sop, stats, progress)
            if n > 0: stats["cells_highlighted"] += 1
            progress.update(table=ti, row=0,
                            cells=stats.get("cells_processed", 0),
                            highlights=stats["highlights_applied"], elapsed=0)

    else:
        # ── EoC / Hotspot / Fun Fact: paragraph-based detection ───────────────
        use_eoc = sop.structural_rules.get(
            "translate_all_table_cells_in_spanish_section", False
        )
        spanish_para_idx = find_spanish_section_start_para_idx(doc, sop)
        progress.log(f"Spanish section: paragraphs[{spanish_para_idx}:] "
                     f"(total: {len(doc.paragraphs)})")

        if use_eoc:
            # EoC: process body paragraphs directly (they ARE the content)
            spanish_paras = doc.paragraphs[spanish_para_idx:]
            n = _process_eoc_paragraphs(
                spanish_paras, glossary, sop, stats, progress, report
            )
            if n > 0: stats["cells_highlighted"] += 1

            # Also process any tables in the Spanish section
            # Find first table that appears AFTER the Spanish marker paragraph
            marker = sop.spanish_section_marker.strip().lower()
            body   = doc.element.body
            found_marker = False
            table_idx    = 0
            for child in body:
                tag = child.tag.split("}")[-1]
                if tag == "p":
                    texts = [t.text or "" for t in child.findall(".//" + qn("w:t"))]
                    if marker in "".join(texts).strip().lower():
                        found_marker = True
                elif tag == "tbl":
                    if found_marker:
                        tbl = doc.tables[table_idx]
                        stats["tables_processed"] += 1
                        seen = set()
                        for row in tbl.rows:
                            for cell in row.cells:
                                if id(cell._tc) in seen: continue
                                seen.add(id(cell._tc))
                                for para in cell.paragraphs:
                                    t = para.text.strip()
                                    if not t or _is_skip(t): continue
                                    stats["paragraphs_processed"] += 1
                                    nt = _process_para(para, 0, glossary, sop)
                                    stats["highlights_applied"] += nt
                    table_idx += 1

        else:
            # Hotspot / Fun Fact: 2-column tables after Spanish marker
            # Find table index of first table after the marker
            marker = sop.spanish_section_marker.strip().lower()
            body   = doc.element.body
            found_marker = False
            table_idx    = 0
            start_tbl    = 0
            for child in body:
                tag = child.tag.split("}")[-1]
                if tag == "p":
                    texts = [t.text or "" for t in child.findall(".//" + qn("w:t"))]
                    if marker in "".join(texts).strip().lower():
                        found_marker = True
                        start_tbl = table_idx
                elif tag == "tbl":
                    table_idx += 1

            for ti in range(start_tbl, len(doc.tables)):
                tbl = doc.tables[ti]
                stats["tables_processed"] += 1
                n = _process_two_col_table(tbl, glossary, sop, stats, progress)
                if n > 0: stats["cells_highlighted"] += 1

    return doc, report
