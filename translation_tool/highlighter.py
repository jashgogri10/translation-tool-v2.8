"""
highlighter.py
--------------
Run-level highlighting engine with surgical run splitting.
NEVER rewrites whole paragraphs. NEVER damages formatting.
Uses cyan highlight to match reference document exactly.
"""

import copy
import logging
from typing import Optional

from docx.oxml.ns import qn
from docx.oxml import OxmlElement

logger = logging.getLogger(__name__)

# Word highlight colour names (w:highlight val attribute)
HIGHLIGHT_VAL_MAP = {
    "cyan":         "cyan",
    "CYAN":         "cyan",
    "yellow":       "yellow",
    "YELLOW":       "yellow",
    "green":        "green",
    "GREEN":        "green",
    "pink":         "pink",
    "PINK":         "pink",
    "brightGreen":  "brightGreen",
}

def _highlight_val(color_name: str) -> str:
    return HIGHLIGHT_VAL_MAP.get(color_name, "cyan")


# ─── Remove existing highlights ───────────────────────────────────────────────

def remove_existing_highlights(paragraph_ref) -> None:
    """Strip all highlight formatting from a paragraph before re-processing."""
    try:
        for run in paragraph_ref.runs:
            rPr = run._r.find(qn("w:rPr"))
            if rPr is not None:
                h = rPr.find(qn("w:highlight"))
                if h is not None:
                    rPr.remove(h)
    except Exception as e:
        logger.warning(f"Could not remove existing highlights: {e}")


# ─── Apply highlight to a run XML element ─────────────────────────────────────

def _apply_highlight_to_r_el(r_el, val: str) -> None:
    rPr = r_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r_el.insert(0, rPr)
    existing = rPr.find(qn("w:highlight"))
    if existing is not None:
        rPr.remove(existing)
    h_el = OxmlElement("w:highlight")
    h_el.set(qn("w:val"), val)
    rPr.append(h_el)


def _apply_highlight_to_run(run, val: str) -> None:
    _apply_highlight_to_r_el(run._r, val)


# ─── Run splitting ─────────────────────────────────────────────────────────────

def _split_run_at_offset(run, offset: int):
    """Split run at char offset. Returns (left_run_el, right_run_el)."""
    original = run.text
    left_text  = original[:offset]
    right_text = original[offset:]

    run.text = left_text

    right_el = copy.deepcopy(run._r)
    t_el = right_el.find(qn("w:t"))
    if t_el is not None:
        t_el.text = right_text
        if right_text and (right_text[0] == " " or right_text[-1] == " "):
            t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    run._r.addnext(right_el)
    return run._r, right_el


# ─── Map character offset to runs ─────────────────────────────────────────────

def _runs_for_value_region(paragraph_ref, value_start: int):
    """
    Return list of (run, split_at) for runs that contain the value region.
    split_at > 0 means this run needs splitting at that offset.
    split_at == 0 means highlight the entire run.
    """
    runs = paragraph_ref.runs
    if not runs:
        return []

    char_pos = 0
    result = []
    started = False

    for run in runs:
        run_len = len(run.text)
        run_end = char_pos + run_len

        if not started:
            if run_end <= value_start:
                char_pos = run_end
                continue
            elif char_pos < value_start <= run_end:
                split_at = value_start - char_pos
                result.append((run, split_at))
                started = True
            else:
                result.append((run, 0))
                started = True
        else:
            result.append((run, 0))

        char_pos = run_end

    return result


# ─── Public API ───────────────────────────────────────────────────────────────

def highlight_paragraph_value(paragraph_ref, value_start: int,
                               highlight_color: str = "cyan",
                               label: str = "") -> int:
    """
    Highlight the value portion of a paragraph (everything from value_start onward).
    Splits runs surgically when label/value boundary falls mid-run.
    Returns count of highlighted runs.
    """
    val = _highlight_val(highlight_color)
    remove_existing_highlights(paragraph_ref)

    if value_start == 0:
        count = 0
        for run in paragraph_ref.runs:
            if run.text:  # highlight even whitespace-only runs (matches reference)
                _apply_highlight_to_run(run, val)
                count += 1
        return count

    mapped = _runs_for_value_region(paragraph_ref, value_start)
    if not mapped:
        return 0

    highlighted = 0
    for run, split_at in mapped:
        if split_at > 0:
            _, right_el = _split_run_at_offset(run, split_at)
            # Only highlight right part if it has actual content
            right_text = right_el.find(qn("w:t"))
            if right_text is not None and right_text.text:
                _apply_highlight_to_r_el(right_el, val)
                highlighted += 1
        else:
            if run.text:
                _apply_highlight_to_run(run, val)
                highlighted += 1

    logger.debug(f"Highlighted {highlighted} runs for [{label}] at offset {value_start}")
    return highlighted


def highlight_full_paragraph(paragraph_ref, highlight_color: str = "cyan") -> int:
    """Highlight all runs in a paragraph (multiline continuation blocks)."""
    val = _highlight_val(highlight_color)
    remove_existing_highlights(paragraph_ref)
    count = 0
    for run in paragraph_ref.runs:
        if run.text:
            _apply_highlight_to_run(run, val)
            count += 1
    return count
