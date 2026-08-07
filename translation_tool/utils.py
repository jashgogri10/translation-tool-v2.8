"""
utils.py — Shared utility helpers.
"""
import os
import re
import logging
from datetime import datetime

logger = logging.getLogger(__name__)


def safe_filename(name: str) -> str:
    """Sanitize a filename, removing unsafe characters."""
    name = re.sub(r'[^\w\s\-.]', '_', name)
    return name.strip()


def timestamp_suffix() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def file_size_mb(path: str) -> float:
    try:
        return round(os.path.getsize(path) / (1024 * 1024), 2)
    except Exception:
        return 0.0


def truncate(text: str, max_len: int = 80) -> str:
    if len(text) <= max_len:
        return text
    return text[:max_len - 3] + "..."
