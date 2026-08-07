"""
sop_loader.py — Loads, validates, and exposes SOP rule files at runtime.
"""

import json
import os
import logging
from typing import Optional

logger = logging.getLogger(__name__)

from config import RULES_DIR

SOP_FILE_MAP = {
    "V2 Chapter Manuscript":  "v2_rules.json",
    "Unit Intro/Wrapup":      "unit_intro_rules.json",
    "Interactive Timeline":   "interactive_timeline_rules.json",
    "End-of-Course Projects": "end_of_course_rules.json",
    "Hotspot":                "hotspot_rules.json",
    "Fun Fact":               "fun_fact_rules.json",
    "V1 Chapter Manuscript":  "v1_rules.json",
    "Echo":                   "echo_rules.json",
}

SOP_STATUS = {
    "V2 Chapter Manuscript":  "active",
    "Unit Intro/Wrapup":      "active",
    "Interactive Timeline":   "active",
    "End-of-Course Projects": "active",
    "Hotspot":                "active",
    "Fun Fact":               "active",
    "V1 Chapter Manuscript":  "coming_soon",
    "Echo":                   "coming_soon",
}


class SOPProfile:
    def __init__(self, data: dict):
        self._data = data
        self.name:               str  = data.get("name", "Unknown")
        self.version:            str  = data.get("version", "0.0")
        self.status:             str  = SOP_STATUS.get(data.get("name",""), "active")
        self.detection_strategy: str  = data.get("detection_strategy", "green_cells")
        self.green_shades:       set  = set(s.upper() for s in data.get("green_shades", []))
        self.fields:             dict = data.get("fields", {})
        self.ignore_fields:      list = data.get("ignore_fields", [])
        self.ignore_markers:     list = data.get("ignore_markers", [])
        self.ignore_styles:      list = data.get("ignore_styles", [])
        self.ignore_colors:      list = [c.upper() for c in data.get("ignore_colors", [])]
        self.multiline_fields:   list = data.get("multiline_fields", [])
        self.highlight_color:    str  = data.get("highlight_color", "yellow")
        self.structural_rules:   dict = data.get("structural_rules", {})
        # Spanish-tab specific
        self.spanish_section_marker:       str  = data.get("spanish_section_marker", "Spanish Translation")
        self.spanish_section_marker_shade: Optional[str] = data.get("spanish_section_marker_shade")

    def is_active(self) -> bool:
        return self.status != "coming_soon"

    def is_green_shade(self, fill: Optional[str]) -> bool:
        if not fill: return False
        return fill.upper() in self.green_shades

    def is_ignore_marker(self, text: str) -> bool:
        stripped = text.strip()
        stripped_lower = stripped.lower()
        return any(
            stripped_lower == m.lower() or
            stripped_lower.startswith(m.lower() + " ") or
            stripped_lower.startswith(m.lower() + ":")
            for m in self.ignore_markers
        )

    def is_ignore_field(self, label: str) -> bool:
        stripped = label.strip().rstrip(":")
        return any(stripped.lower() == f.lower() for f in self.ignore_fields)

    def get_field_config(self, label: str) -> Optional[dict]:
        stripped = label.strip().rstrip(":")
        for field_name, config in self.fields.items():
            if stripped.lower() == field_name.lower():
                return config
        return None

    def is_multiline_field(self, label: str) -> bool:
        stripped = label.strip().rstrip(":")
        return any(stripped.lower() == f.lower() for f in self.multiline_fields)

    def raw(self) -> dict:
        return self._data


def load_sop(sop_name: str) -> SOPProfile:
    if sop_name not in SOP_FILE_MAP:
        raise ValueError(f"Unknown SOP: '{sop_name}'. Available: {list(SOP_FILE_MAP.keys())}")
    filename = SOP_FILE_MAP[sop_name]
    filepath = os.path.join(RULES_DIR, filename)
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"SOP rule file not found: {filepath}")
    with open(filepath, "r", encoding="utf-8") as f:
        data = json.load(f)
    logger.info(f"Loaded SOP: {data.get('name')} v{data.get('version','?')}")
    return SOPProfile(data)


def list_sop_profiles() -> list:
    return list(SOP_FILE_MAP.keys())


def get_sop_status(name: str) -> str:
    return SOP_STATUS.get(name, "active")
