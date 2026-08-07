"""
replacement_engine.py
---------------------
Glossary replacement + yellow/cyan dual-highlight.

CRITICAL FIX: Apply all replacements first, then apply yellow highlights
in a SECOND PASS using the FINAL rebuilt positions.
This avoids the position-shift problem where earlier replacements move
later text, invalidating stored yellow positions.

Strategy:
  1. Replace all terms right-to-left (no position drift for earlier terms)
  2. Rebuild mapper
  3. Find each Spanish term in the final text and yellow-highlight it
  4. Cyan-highlight remaining English regions
"""

import re
import logging
from typing import List, Tuple
from dataclasses import dataclass

from run_mapper import RunMapper
from glossary_engine import GlossaryDB

logger = logging.getLogger(__name__)


@dataclass
class ReplacementResult:
    original_text: str
    processed_text: str
    value_start: int
    replacements: List[dict]
    yellow_ranges: List[Tuple[int, int]]
    cyan_ranges: List[Tuple[int, int]]
    is_fully_translated: bool
    label: str = ""


def process_paragraph_value(
    paragraph_ref,
    value_start: int,
    glossary: GlossaryDB,
    label: str = "",
) -> ReplacementResult:
    mapper = RunMapper(paragraph_ref)
    mapper.remove_all_highlights()

    full_text  = mapper.full_text()
    value_text = full_text[value_start:]

    if not value_text.strip():
        return ReplacementResult(
            original_text=full_text, processed_text=full_text,
            value_start=value_start, replacements=[],
            yellow_ranges=[], cyan_ranges=[],
            is_fully_translated=False, label=label,
        )

    matches = glossary.find_matches(value_text)

    if not matches:
        v_end = value_start + len(value_text)
        if value_text.strip():
            mapper.apply_highlight_range(value_start, v_end, "cyan")
        return ReplacementResult(
            original_text=full_text, processed_text=mapper.full_text(),
            value_start=value_start, replacements=[],
            yellow_ranges=[], cyan_ranges=[(value_start, v_end)],
            is_fully_translated=False, label=label,
        )

    # ── PASS 1: Apply all replacements RIGHT-TO-LEFT ──────────────────────────
    # Sort descending so earlier positions are unaffected by later replacements
    abs_matches = sorted(
        [(value_start + s, value_start + e, orig, spa)
         for (s, e, orig, spa) in matches],
        key=lambda x: x[0],
        reverse=True,
    )

    replacements = []
    spanish_terms = []  # track what Spanish strings we inserted

    for (abs_s, abs_e, orig, spa) in abs_matches:
        success = mapper.replace_text_range(abs_s, abs_e, spa)
        if success:
            replacements.append({
                "english": orig,
                "spanish": spa,
            })
            spanish_terms.append(spa)

    # ── PASS 2: Rebuild, then find each Spanish term and yellow-highlight ──────
    mapper._rebuild()
    new_full  = mapper.full_text()
    new_value = new_full[value_start:]

    occupied  = set()
    yellow_ranges = []

    # Find each inserted Spanish term in the new value text (longest first)
    for spa in sorted(set(spanish_terms), key=len, reverse=True):
        try:
            pattern = re.compile(re.escape(spa), re.IGNORECASE)
        except re.error:
            continue
        for m in pattern.finditer(new_value):
            abs_s = value_start + m.start()
            abs_e = value_start + m.end()
            pos   = set(range(abs_s, abs_e))
            if pos & occupied:
                continue
            occupied |= pos
            mapper.apply_highlight_range(abs_s, abs_e, "yellow")
            yellow_ranges.append((abs_s, abs_e))

    yellow_ranges.sort(key=lambda x: x[0])

    # ── Check fully translated ─────────────────────────────────────────────────
    new_end = len(new_full)
    unhighlighted = _gaps_text(new_value, yellow_ranges, value_start)
    is_fully = not bool(re.search(r'[A-Za-z]{2,}', unhighlighted))

    # ── PASS 3: Cyan remaining English regions ────────────────────────────────
    cyan_ranges = []
    if not is_fully:
        for (gs, ge) in _find_gaps(value_start, new_end, yellow_ranges):
            seg = new_full[gs:ge]
            if re.search(r'[A-Za-z]{2,}', seg):
                mapper.apply_highlight_range(gs, ge, "cyan")
                cyan_ranges.append((gs, ge))

    return ReplacementResult(
        original_text=full_text,
        processed_text=mapper.full_text(),
        value_start=value_start,
        replacements=replacements,
        yellow_ranges=yellow_ranges,
        cyan_ranges=cyan_ranges,
        is_fully_translated=is_fully,
        label=label,
    )


def process_full_paragraph_value(paragraph_ref, glossary, label=""):
    return process_paragraph_value(paragraph_ref, 0, glossary, label)


def apply_cyan_only(paragraph_ref):
    mapper = RunMapper(paragraph_ref)
    mapper.remove_all_highlights()
    ft = mapper.full_text()
    if ft.strip():
        mapper.apply_highlight_range(0, len(ft), "cyan")


def remove_existing_highlights(paragraph_ref):
    RunMapper(paragraph_ref).remove_all_highlights()


def _find_gaps(v_start, v_end, yellow):
    gaps, cur = [], v_start
    for (ys, ye) in sorted(yellow):
        if ys > cur: gaps.append((cur, ys))
        cur = max(cur, ye)
    if cur < v_end: gaps.append((cur, v_end))
    return gaps


def _gaps_text(value_text, yellow, v_start):
    result, cur = "", 0
    for (ys, ye) in sorted(yellow):
        rs = ys - v_start
        re_ = ye - v_start
        if rs > cur: result += value_text[cur:rs]
        cur = max(cur, re_)
    return result + value_text[cur:]


def get_inline_bracket_value_start(full_text: str) -> int:
    """
    If paragraph starts with [Incorrect], [Correct], [True], [False] etc,
    return the char offset AFTER the bracket tag + trailing space.
    Returns 0 if no inline bracket prefix found.
    """
    import re
    m = re.match(r'^\[(Incorrect|Correct|True|False)\]\s*', full_text, re.IGNORECASE)
    if m:
        return m.end()
    return 0
