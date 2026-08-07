"""
run_mapper.py
-------------
Character-to-run mapper with surgical run splitting and highlighting.
All operations are ITERATIVE — no recursion anywhere.
"""

import copy
import logging
from dataclasses import dataclass, field
from typing import List, Optional, Tuple

from docx.oxml.ns import qn
from docx.oxml import OxmlElement

logger = logging.getLogger(__name__)

HIGHLIGHT_VAL = {
    "cyan":      "cyan",
    "CYAN":      "cyan",
    "turquoise": "cyan",
    "yellow":    "yellow",
    "YELLOW":    "yellow",
    "green":     "green",
    "GREEN":     "green",
    "pink":      "pink",
    "PINK":      "pink",
    "none":      None,
}


@dataclass
class RunSpan:
    run_ref:       object
    run_el:        object
    char_start:    int
    char_end:      int
    original_text: str


@dataclass
class HighlightedRange:
    start: int
    end:   int
    color: str


class RunMapper:
    def __init__(self, paragraph_ref):
        self.para      = paragraph_ref
        self.spans:     List[RunSpan]        = []
        self.highlighted: List[HighlightedRange] = []
        self._build()

    def _build(self):
        self.spans = []
        pos = 0
        for run in self.para.runs:
            text = run.text or ""
            self.spans.append(RunSpan(
                run_ref=run, run_el=run._r,
                char_start=pos, char_end=pos + len(text),
                original_text=text,
            ))
            pos += len(text)

    def _rebuild(self):
        self._build()

    def full_text(self) -> str:
        return "".join(s.original_text for s in self.spans)

    # ── Highlight application (ITERATIVE — no recursion) ─────────────────────

    def apply_highlight_range(self, char_start: int, char_end: int,
                               color: str) -> int:
        """
        Apply highlight to [char_start, char_end).
        Yellow has priority — cyan never overwrites yellow.
        Fully iterative — no recursive calls.
        """
        val = HIGHLIGHT_VAL.get(color, color)

        # Build list of sub-ranges to actually highlight (after removing
        # regions already yellow when applying cyan)
        ranges_to_apply: List[Tuple[int, int]] = []

        if val == "cyan":
            # Subtract any existing yellow ranges from the requested range
            yellow_ranges = sorted(
                [(hr.start, hr.end) for hr in self.highlighted if hr.color == "yellow"],
                key=lambda x: x[0]
            )
            cursor = char_start
            for ys, ye in yellow_ranges:
                if ye <= cursor:
                    continue
                if ys >= char_end:
                    break
                # Gap before this yellow range
                if cursor < ys:
                    ranges_to_apply.append((cursor, min(ys, char_end)))
                cursor = max(cursor, ye)
            # Remaining gap after last yellow range
            if cursor < char_end:
                ranges_to_apply.append((cursor, char_end))
        else:
            ranges_to_apply = [(char_start, char_end)]

        count = 0
        for rs, re_ in ranges_to_apply:
            count += self._apply_range_direct(rs, re_, val)
            self.highlighted.append(HighlightedRange(start=rs, end=re_, color=val or "none"))

        return count

    def _apply_range_direct(self, char_start: int, char_end: int,
                             val: Optional[str]) -> int:
        """Apply highlight directly to runs in [char_start, char_end). Iterative."""
        # Split at boundaries if needed
        affected = [s for s in self.spans
                    if s.char_start < char_end and s.char_end > char_start]
        if not affected:
            return 0

        # Split first span if it starts before char_start
        first = affected[0]
        if first.char_start < char_start:
            self._split_span(first, char_start - first.char_start)
            self._rebuild()
            return self._apply_range_direct(char_start, char_end, val)

        # Split last span if it ends after char_end
        last = affected[-1]
        if last.char_end > char_end:
            self._split_span(last, char_end - last.char_start)
            self._rebuild()
            return self._apply_range_direct(char_start, char_end, val)

        # Now apply to all fully-contained spans
        count = 0
        for span in [s for s in self.spans
                     if s.char_start >= char_start and s.char_end <= char_end]:
            if span.original_text:
                self._set_run_highlight(span.run_el, val)
                count += 1
        return count

    def remove_all_highlights(self):
        for run in self.para.runs:
            rPr = run._r.find(qn("w:rPr"))
            if rPr is not None:
                h = rPr.find(qn("w:highlight"))
                if h is not None:
                    rPr.remove(h)
        self.highlighted = []

    # ── Text replacement ──────────────────────────────────────────────────────

    def replace_text_range(self, char_start: int, char_end: int,
                            new_text: str) -> bool:
        affected = [s for s in self.spans
                    if s.char_start < char_end and s.char_end > char_start]
        if not affected:
            return False

        first = affected[0]
        if first.char_start < char_start:
            self._split_span(first, char_start - first.char_start)
            self._rebuild()
            return self.replace_text_range(char_start, char_end, new_text)

        last = affected[-1]
        if last.char_end > char_end:
            self._split_span(last, char_end - last.char_start)
            self._rebuild()
            return self.replace_text_range(char_start, char_end, new_text)

        target = [s for s in self.spans
                  if s.char_start >= char_start and s.char_end <= char_end]
        if not target:
            return False

        first_span = target[0]
        self._set_run_text(first_span.run_el, new_text)
        first_span.original_text = new_text
        first_span.char_end = first_span.char_start + len(new_text)

        for span in target[1:]:
            self._set_run_text(span.run_el, "")
            span.original_text = ""
            span.char_end = span.char_start

        self._rebuild()
        return True

    # ── XML helpers ───────────────────────────────────────────────────────────

    def _split_span(self, span: RunSpan, offset: int):
        if offset <= 0 or offset >= len(span.original_text):
            return
        left_text  = span.original_text[:offset]
        right_text = span.original_text[offset:]
        self._set_run_text(span.run_el, left_text)
        right_el = copy.deepcopy(span.run_el)
        t_el = right_el.find(qn("w:t"))
        if t_el is not None:
            t_el.text = right_text
            if right_text and (right_text[0] == " " or right_text[-1] == " "):
                t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        span.run_el.addnext(right_el)

    def _set_run_text(self, run_el, text: str):
        t_el = run_el.find(qn("w:t"))
        if t_el is None:
            t_el = OxmlElement("w:t")
            run_el.append(t_el)
        t_el.text = text
        if text and (text[0] == " " or text[-1] == " "):
            t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        elif "{http://www.w3.org/XML/1998/namespace}space" in t_el.attrib:
            del t_el.attrib["{http://www.w3.org/XML/1998/namespace}space"]

    def _set_run_highlight(self, run_el, val: Optional[str]):
        rPr = run_el.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            run_el.insert(0, rPr)
        existing = rPr.find(qn("w:highlight"))
        if existing is not None:
            rPr.remove(existing)
        if val:
            h_el = OxmlElement("w:highlight")
            h_el.set(qn("w:val"), val)
            rPr.append(h_el)
