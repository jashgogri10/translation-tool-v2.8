"""
comparison_engine.py
--------------------
Compares two folders of DOCX files (Tool Output vs Customer Shared),
identifies text differences, generates comparison DOCX files and CSV summary.
"""

import os
import csv
import logging
from datetime import datetime
from typing import List, Dict, Tuple, Optional

from docx import Document

logger = logging.getLogger(__name__)

from config import COMPARE_DIR
os.makedirs(COMPARE_DIR, exist_ok=True)


# ── Text extraction ───────────────────────────────────────────────────────────

def _extract_text_map(docx_path: str) -> Dict[str, str]:
    """
    Extract all paragraph texts from a DOCX, keyed by position identifier.
    Returns {table_row_cell_para: text}
    """
    doc = Document(docx_path)
    result = {}
    for ti, tbl in enumerate(doc.tables):
        seen = set()
        for ri, row in enumerate(tbl.rows):
            for ci, cell in enumerate(row.cells):
                if id(cell._tc) in seen:
                    continue
                seen.add(id(cell._tc))
                for pi, para in enumerate(cell.paragraphs):
                    key = f"T{ti}R{ri}C{ci}P{pi}"
                    result[key] = para.text.strip()
    return result


# ── Comparison result ─────────────────────────────────────────────────────────

class FileDiff:
    def __init__(self, filename: str):
        self.filename = filename
        self.differences: List[Dict] = []
        self.match_count: int = 0
        self.total_compared: int = 0

    @property
    def mismatch_count(self):
        return len(self.differences)

    @property
    def match_rate(self):
        if self.total_compared == 0:
            return 0.0
        return round(self.match_count / self.total_compared * 100, 1)


class CompareResult:
    def __init__(self):
        self.file_diffs: List[FileDiff] = []
        self.missing_in_b: List[str] = []
        self.missing_in_a: List[str] = []
        self.output_dir: str = ""
        self.csv_path: str = ""
        self.generated_at: str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# ── Core engine ───────────────────────────────────────────────────────────────

def compare_folders(folder_a: str, folder_b: str,
                    output_dir: str = None,
                    progress_callback=None) -> CompareResult:
    """
    Compare all DOCX files between folder_a (tool output) and folder_b (customer).
    Returns a CompareResult with diffs and paths to generated outputs.
    """
    output_dir = output_dir or os.path.join(COMPARE_DIR,
                                             datetime.now().strftime("%Y%m%d_%H%M%S"))
    os.makedirs(output_dir, exist_ok=True)

    result = CompareResult()
    result.output_dir = output_dir

    # Find files in both folders
    def _docx_files(folder):
        return {f.lower(): os.path.join(folder, f)
                for f in os.listdir(folder)
                if f.lower().endswith(".docx")}

    files_a = _docx_files(folder_a)
    files_b = _docx_files(folder_b)

    all_names = sorted(set(files_a) | set(files_b))
    result.missing_in_b = [n for n in all_names if n not in files_b]
    result.missing_in_a = [n for n in all_names if n not in files_a]

    # Compare matched files
    matched = [n for n in all_names if n in files_a and n in files_b]

    for i, name in enumerate(matched):
        if progress_callback:
            progress_callback(current=i+1, total=len(matched), filename=name)

        try:
            diff = _compare_files(files_a[name], files_b[name], name, output_dir)
            result.file_diffs.append(diff)
        except Exception as e:
            logger.error(f"Error comparing {name}: {e}")

    # Generate CSV summary
    result.csv_path = _write_csv(result, output_dir)
    return result


def _compare_files(path_a: str, path_b: str,
                   filename: str, output_dir: str) -> FileDiff:
    """Compare two DOCX files paragraph by paragraph."""
    diff = FileDiff(filename)

    map_a = _extract_text_map(path_a)
    map_b = _extract_text_map(path_b)

    all_keys = sorted(set(map_a) | set(map_b))
    diff.total_compared = len(all_keys)

    for key in all_keys:
        text_a = map_a.get(key, "")
        text_b = map_b.get(key, "")

        if not text_a and not text_b:
            diff.total_compared -= 1
            continue

        if text_a == text_b:
            diff.match_count += 1
        else:
            diff.differences.append({
                "location": key,
                "tool_output": text_a,
                "customer":    text_b,
            })

    # Generate comparison DOCX
    _write_comparison_docx(diff, path_a, path_b, output_dir)
    return diff


def _write_comparison_docx(diff: FileDiff, path_a: str,
                            path_b: str, output_dir: str):
    """Generate a side-by-side comparison DOCX for one file pair."""
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = Document()
    doc.add_heading(f"Comparison: {diff.filename}", level=1)
    doc.add_paragraph(
        f"Match rate: {diff.match_rate}% "
        f"({diff.match_count} matched, {diff.mismatch_count} differences)"
    )

    if not diff.differences:
        doc.add_paragraph("✓ Files are identical.")
    else:
        tbl = doc.add_table(rows=1, cols=3)
        tbl.style = "Table Grid"
        hdr = tbl.rows[0].cells
        hdr[0].text = "Location"
        hdr[1].text = "Tool Output (A)"
        hdr[2].text = "Customer (B)"

        for d in diff.differences[:500]:  # cap at 500 rows
            row = tbl.add_row().cells
            row[0].text = d["location"]
            row[1].text = d["tool_output"] or "(empty)"
            row[2].text = d["customer"]    or "(empty)"

    base = os.path.splitext(diff.filename)[0]
    out_path = os.path.join(output_dir, f"{base}_comparison.docx")
    doc.save(out_path)


def _write_csv(result: CompareResult, output_dir: str) -> str:
    csv_path = os.path.join(output_dir, "comparison_summary.csv")
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["File", "Match Rate %", "Matched", "Differences",
                         "Total Compared", "Status"])
        for fd in result.file_diffs:
            writer.writerow([
                fd.filename, fd.match_rate, fd.match_count,
                fd.mismatch_count, fd.total_compared,
                "OK" if fd.mismatch_count == 0 else "HAS DIFFERENCES"
            ])
        if result.missing_in_b:
            writer.writerow([])
            writer.writerow(["Missing in Folder B (Customer):"])
            for f in result.missing_in_b:
                writer.writerow([f, "", "", "", "", "MISSING"])
        if result.missing_in_a:
            writer.writerow([])
            writer.writerow(["Missing in Folder A (Tool Output):"])
            for f in result.missing_in_a:
                writer.writerow([f, "", "", "", "", "MISSING"])
    return csv_path
