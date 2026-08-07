"""
rules_engine.py — V2 SOP interpretation layer (production-final).

Key fix: orphan paragraphs in green cells are highlighted regardless of length.
The suppress_orphan_from_bracket mechanism handles Spanish body text correctly.
"""

import re
import logging
from typing import Optional
from dataclasses import dataclass

from models import ParagraphNode
from sop_loader import SOPProfile

logger = logging.getLogger(__name__)

INLINE_BRACKET_ANNOTATIONS = frozenset([
    "[incorrect]", "[correct]", "[true]", "[false]",
])


@dataclass
class ProcessingState:
    active_multiline_field: Optional[str] = None
    inside_translation_block: bool = False
    suppress_orphan_from_bracket: bool = False
    current_table: int = 0
    current_row: int = 0
    current_col: int = 0

    def reset_multiline(self):
        self.active_multiline_field = None
        self.inside_translation_block = False

    def start_multiline(self, field_name: str):
        self.active_multiline_field = field_name
        self.inside_translation_block = True


def _normalize_quotes(text: str) -> str:
    """Normalize curly/smart quotes to straight ASCII for reliable matching."""
    return (text
            .replace('\u2019', "'").replace('\u2018', "'")
            .replace('\u201c', '"').replace('\u201d', '"')
            .replace('\u2013', '-').replace('\u2014', '-'))


def _detect_label(text: str, sop: SOPProfile) -> Optional[tuple]:
    all_labels = list(sop.fields.keys()) + sop.ignore_fields
    sorted_labels = sorted(all_labels, key=len, reverse=True)
    # Normalize smart quotes in text before matching
    norm_text = _normalize_quotes(text)
    stripped = norm_text.lstrip()
    leading = len(text) - len(stripped)
    for label in sorted_labels:
        norm_label = _normalize_quotes(label)
        m = re.match(r"^" + re.escape(norm_label) + r"[\s]*:[\s]*", stripped, re.IGNORECASE)
        if m:
            return (label, leading + m.end())
    return None


def _run_is_ignorable(run_node, sop: SOPProfile) -> bool:
    if run_node.is_hyperlink:
        return True
    if run_node.font_color and run_node.font_color.upper() in [c.upper() for c in sop.ignore_colors]:
        return True
    if run_node.style_name and run_node.style_name.lower() in [s.lower() for s in sop.ignore_styles]:
        return True
    return False


def _value_is_ignorable(value: str, sop: SOPProfile) -> bool:
    patterns = sop._data.get("ignore_value_patterns", [])
    v = value.strip()
    for p in patterns:
        if re.match(p, v, re.IGNORECASE):
            return True
    return False


def _is_bracket_line(text: str) -> bool:
    return bool(re.match(r"^\[.*\]\s*$", text.strip(), re.DOTALL))


def _is_suppressing_bracket(text: str) -> bool:
    """All bracket lines suppress orphan except inline annotations like [Incorrect]."""
    stripped = text.strip()
    if not _is_bracket_line(stripped):
        return False
    return stripped.lower() not in INLINE_BRACKET_ANNOTATIONS


def _looks_like_standards_code(text: str) -> bool:
    stripped = text.strip()
    if not stripped:
        return False
    if re.match(r'^[A-Z]{2,}\.[A-Z]{2,}\.', stripped):
        return True
    parts = [p.strip() for p in stripped.split(',') if p.strip()]
    if len(parts) >= 2 and all(re.match(r'^[A-Za-z0-9\.\-]+$', p) for p in parts):
        return True
    return False


def _is_ignore_field_no_colon(text: str, sop: SOPProfile) -> bool:
    stripped = text.strip()
    for field in sop.ignore_fields:
        if stripped.lower() == field.lower():
            return True
    return False


def _is_highlightable_orphan(stripped: str) -> bool:
    """
    Any non-empty content that should be highlighted as orphan in a green cell.
    Accepts short headings AND long body text paragraphs alike.
    Only excludes: empty, all-caps markers, pure punctuation/numbers.
    """
    if not stripped:
        return False
    # Must have at least one alphabetic character
    if not re.search(r'[A-Za-zÀ-ÿ]', stripped):
        return False
    # Skip very short fragments (1-2 chars)
    if len(stripped) < 3:
        return False
    return True


@dataclass
class ParagraphDecision:
    action: str = "skip"
    label: Optional[str] = None
    value_start: int = 0
    field_config: Optional[dict] = None
    full_text: str = ""


def classify_paragraph(para: ParagraphNode, state: ProcessingState,
                        sop: SOPProfile) -> ParagraphDecision:
    full_text = para.full_text()
    decision  = ParagraphDecision(full_text=full_text)
    stripped  = full_text.strip()

    # ── Empty paragraph ───────────────────────────────────────────────────────
    if not stripped:
        if state.inside_translation_block:
            decision.action = "continue_multiline"
            decision.label  = state.active_multiline_field
        return decision

    # ── Bracket lines ─────────────────────────────────────────────────────────
    if _is_bracket_line(stripped):
        if sop.structural_rules.get("ignore_bracket_prefixed_lines", True):
            if _is_suppressing_bracket(stripped):
                state.suppress_orphan_from_bracket = True
                state.reset_multiline()
            return decision

    # ── Ignore markers (Text Style, Interactive, BLOCK…) ─────────────────────
    # These do NOT clear suppress_orphan_from_bracket so suppression persists
    if sop.is_ignore_marker(stripped):
        state.reset_multiline()
        return decision

    # ── Standards-code lines ──────────────────────────────────────────────────
    if _looks_like_standards_code(stripped):
        state.reset_multiline()
        return decision

    # ── All runs ignorable (hyperlinks / blue text) ───────────────────────────
    non_empty = [r for r in para.runs if r.text.strip()]
    if non_empty and all(_run_is_ignorable(r, sop) for r in non_empty):
        return decision

    # ── Standalone ignore-field label with no colon ───────────────────────────
    if _is_ignore_field_no_colon(stripped, sop):
        state.reset_multiline()
        return decision

    # ── Field label detection ─────────────────────────────────────────────────
    label_result = _detect_label(full_text, sop)
    if label_result:
        label, value_start = label_result
        label_key = label.strip()
        state.suppress_orphan_from_bracket = False  # real field clears suppression

        if sop.is_ignore_field(label_key):
            state.reset_multiline()
            return decision

        field_config = sop.get_field_config(label_key)
        if field_config:
            value_text = full_text[value_start:]
            is_ignorable = _value_is_ignorable(value_text, sop)

            if field_config.get("multiline", False) and not is_ignorable:
                state.start_multiline(label_key)
            else:
                state.reset_multiline()

            if value_text.strip() and not is_ignorable:
                decision.action      = "highlight_value"
                decision.label       = label_key
                decision.value_start = value_start
                decision.field_config = field_config
            return decision

        state.reset_multiline()
        return decision

    # ── Non-empty, no label ───────────────────────────────────────────────────
    if state.inside_translation_block and state.active_multiline_field:
        state.suppress_orphan_from_bracket = False
        decision.action      = "continue_multiline"
        decision.label       = state.active_multiline_field
        decision.value_start = 0
        return decision

    # ── Bracket-suppressed orphan (Spanish body text) ─────────────────────────
    if state.suppress_orphan_from_bracket:
        # Suppression stays active for following paragraphs
        return decision

    # ── Orphan content in green cell → highlight ──────────────────────────────
    if sop.structural_rules.get("highlight_orphan_paragraphs_in_green_cells", False):
        if (_is_highlightable_orphan(stripped)
                and not _is_bracket_line(stripped)
                and not sop.is_ignore_marker(stripped)
                and not _looks_like_standards_code(stripped)):
            decision.action      = "highlight_full"
            decision.value_start = 0
            logger.debug(f"Orphan HL: {stripped[:60]!r}")

    return decision
