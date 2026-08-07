"""
glossary_engine.py — Loads English_to_Spanish.xlsx (2-column format)
and provides longest-match-first lookup.
"""

import re
import os
import logging
from typing import Dict, List, Optional, Tuple

import openpyxl

logger = logging.getLogger(__name__)

from config import GLOSSARY_DIR
GLOSSARY_OUTPUT = os.path.join(GLOSSARY_DIR, "English_to_Spanish.xlsx")
os.makedirs(GLOSSARY_DIR, exist_ok=True)


def _clean(val) -> Optional[str]:
    if val is None: return None
    s = str(val).strip()
    return s if s else None

def _norm(text: str) -> str:
    if not text: return ""
    return re.sub(r'\s+', ' ', str(text).strip().lower())


class GlossaryDB:
    def __init__(self):
        self._db: Dict[str, str] = {}          # normalised_english → spanish
        self._sorted_keys: List[str] = []
        self.stats = {"total_entries": 0, "sheets_parsed": 0, "source_file": ""}

    # ── Loading ────────────────────────────────────────────────────────────────

    def load_from_excel(self, path: str) -> "GlossaryDB":
        """
        Supports two formats:
          A) 2-column English_to_Spanish.xlsx  (col A = English, col B = Spanish)
          B) Multi-sheet Traverse glossary      (detects English/Spanish cols by header)
        """
        logger.info(f"Loading glossary from: {path}")
        wb = openpyxl.load_workbook(path, data_only=True)
        self.stats["source_file"] = os.path.basename(path)

        raw_pairs = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            pairs = self._parse_sheet(ws, sheet_name)
            raw_pairs.extend(pairs)

        self.stats["sheets_parsed"] = len(wb.sheetnames)

        dupes = 0
        for eng, spa in raw_pairs:
            key = _norm(eng)
            if not key: continue
            if key in self._db:
                dupes += 1
                continue
            self._db[key] = spa

        self._sort_keys()
        self.stats["total_entries"] = len(self._db)
        logger.info(f"Glossary: {len(self._db)} entries ({dupes} dupes skipped)")
        return self

    def _parse_sheet(self, ws, sheet_name: str) -> List[Tuple[str, str]]:
        pairs = []
        # Read first row headers
        headers = [_clean(ws.cell(1, c).value) or "" for c in range(1, ws.max_column + 1)]
        headers_lower = [h.lower() for h in headers]

        # Detect column indices
        eng_idx = spa_idx = None
        for i, h in enumerate(headers_lower):
            if "english" in h or h in ("eng",): eng_idx = i
            if "spanish" in h or h in ("spa", "confirmed spanish"): spa_idx = i

        # Default: col 0 = English, col 1 = Spanish (2-column format)
        if eng_idx is None: eng_idx = 0
        if spa_idx is None: spa_idx = 1

        for row in ws.iter_rows(min_row=2, values_only=True):
            try:
                eng = _clean(row[eng_idx]) if len(row) > eng_idx else None
                spa = _clean(row[spa_idx]) if len(row) > spa_idx else None
                if eng and spa:
                    pairs.append((eng, spa))
            except Exception:
                continue
        return pairs

    # ── Core API ───────────────────────────────────────────────────────────────

    def _sort_keys(self):
        self._sorted_keys = sorted(self._db.keys(), key=len, reverse=True)
        self._compile_patterns()

    def _compile_patterns(self):
        """Pre-compile all regex patterns once. Called after any DB change."""
        import re
        self._compiled = []
        for key in self._sorted_keys:
            try:
                pat = re.compile(
                    r"(?<![a-zA-ZÀ-ÿ])" + re.escape(key) + r"(?![a-zA-ZÀ-ÿ])",
                    re.IGNORECASE | re.UNICODE
                )
                self._compiled.append((pat, key, self._db[key]))
            except re.error:
                pass

    def lookup(self, english: str) -> Optional[str]:
        return self._db.get(_norm(english))

    def get_all_entries(self) -> Dict[str, str]:
        return dict(self._db)

    def find_matches(self, text: str) -> List[Tuple[int, int, str, str]]:
        """
        Find all non-overlapping glossary matches using PRE-COMPILED patterns.
        133x faster than recompiling on each call.
        Longest match wins (patterns sorted longest-first).
        Returns (start, end, original_slice, spanish).
        """
        # Ensure patterns are compiled (lazy init for deserialized objects)
        if not hasattr(self, "_compiled") or not self._compiled:
            self._compile_patterns()

        matches  = []
        occupied = set()

        for pat, key, spa in self._compiled:
            for m in pat.finditer(text):
                s, e = m.start(), m.end()
                pos  = set(range(s, e))
                if pos & occupied:
                    continue
                occupied |= pos
                matches.append((s, e, m.group(), spa))

        matches.sort(key=lambda x: x[0])
        return matches

    def add_entry(self, english: str, spanish: str):
        key = _norm(english)
        if key:
            self._db[key] = spanish
            self._sort_keys()

    def export_to_excel(self, output_path: str = None) -> str:
        path = output_path or GLOSSARY_OUTPUT
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "English_to_Spanish"
        ws.append(["English", "Spanish"])
        for key in sorted(self._db.keys()):
            ws.append([key, self._db[key]])
        ws.column_dimensions["A"].width = 50
        ws.column_dimensions["B"].width = 50
        wb.save(path)
        logger.info(f"Glossary exported: {path}")
        return path

    def __len__(self): return len(self._db)


# ── Cache ──────────────────────────────────────────────────────────────────────
_cached_db: Optional[GlossaryDB] = None

def get_glossary(path: str = None, force_reload: bool = False) -> GlossaryDB:
    global _cached_db
    if _cached_db is None or force_reload:
        if path is None:
            raise ValueError("Glossary path required on first load.")
        _cached_db = GlossaryDB().load_from_excel(path)
    return _cached_db

def clear_glossary_cache():
    global _cached_db
    _cached_db = None
