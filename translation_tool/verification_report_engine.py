"""
verification_report_engine.py
------------------------------
Generates Excel verification reports matching the sample structure:
  - Sheet 1: "Label Verification"  (summary header + per-label rows)
  - Sheet 2: "Common Replacements" (glossary replacement log)
"""

import os
import logging
from datetime import datetime
from typing import List, Dict, Optional

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)

from config import OUTPUTS_DIR
REPORTS_DIR = os.path.join(OUTPUTS_DIR, "reports")
os.makedirs(REPORTS_DIR, exist_ok=True)

# ── Colours ───────────────────────────────────────────────────────────────────
HEADER_FILL   = PatternFill("solid", fgColor="1F4E79")
SECTION_FILL  = PatternFill("solid", fgColor="2E75B6")
ROW_FILL_A    = PatternFill("solid", fgColor="DEEAF1")
ROW_FILL_B    = PatternFill("solid", fgColor="FFFFFF")
MATCH_FILL    = PatternFill("solid", fgColor="E2EFDA")
MISMATCH_FILL = PatternFill("solid", fgColor="FCE4D6")
SKIP_FILL     = PatternFill("solid", fgColor="FFF2CC")

WHITE_BOLD    = Font(bold=True, color="FFFFFF")
DARK_BOLD     = Font(bold=True, color="1F4E79")
NORMAL        = Font(color="000000")


def _header_row(ws, row: int, label: str, value, col_span: int = 8):
    ws.cell(row, 1, label).font = DARK_BOLD
    ws.cell(row, 2, str(value) if value is not None else "")


def _col_header(ws, row: int, headers: List[str]):
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row, ci, h)
        cell.font = WHITE_BOLD
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)


def _set_col_widths(ws, widths: Dict[int, int]):
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w


# ── ReportRow dataclass ───────────────────────────────────────────────────────

class ReportRow:
    def __init__(self, section: str, label: str, occurrence: int,
                 english_value: str, spanish_value: str,
                 english_ref_words: Optional[str],
                 spanish_ref_words: Optional[str],
                 status: str):
        self.section       = section
        self.label         = label
        self.occurrence    = occurrence
        self.english_value = english_value
        self.spanish_value = spanish_value
        self.english_ref_words  = english_ref_words
        self.spanish_ref_words  = spanish_ref_words
        self.status        = status


class ReplacementRow:
    def __init__(self, section: str, label: str, occurrence: int,
                 english_content: str, replaced_spanish: str,
                 replacement_source: str):
        self.section           = section
        self.label             = label
        self.occurrence        = occurrence
        self.english_content   = english_content
        self.replaced_spanish  = replaced_spanish
        self.replacement_source = replacement_source


# ── Main report generator ─────────────────────────────────────────────────────

class VerificationReportEngine:

    def __init__(self):
        self.report_rows:      List[ReportRow]      = []
        self.replacement_rows: List[ReplacementRow] = []
        self.file_name:   str = ""
        self.activity_type: str = ""
        self.label_template: str = "V2"
        self.generated_at: str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def set_metadata(self, file_name: str, activity_type: str = "EHM",
                     label_template: str = "V2"):
        self.file_name      = file_name
        self.activity_type  = activity_type
        self.label_template = label_template
        self.generated_at   = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def add_report_row(self, row: ReportRow):
        self.report_rows.append(row)

    def add_replacement_row(self, row: ReplacementRow):
        self.replacement_rows.append(row)

    def add_from_result(self, result, section: str = "", occurrence: int = 1):
        """Add entries from a ReplacementResult object."""
        from replacement_engine import ReplacementResult

        label = result.label or ""

        # Label Verification row
        status = "Processed"
        if result.is_fully_translated:
            status = "Fully Translated"
        elif result.replacements:
            status = "Partially Translated"
        else:
            status = "Untranslated"

        self.add_report_row(ReportRow(
            section=section,
            label=label + ":" if label and not label.endswith(":") else label,
            occurrence=occurrence,
            english_value=result.original_text[result.value_start:],
            spanish_value=result.processed_text[result.value_start:],
            english_ref_words=", ".join(r["english"] for r in result.replacements) or None,
            spanish_ref_words=", ".join(r["spanish"] for r in result.replacements) or None,
            status=status,
        ))

        # Common Replacements rows
        if result.replacements:
            source = "Common" if result.is_fully_translated else "Mixed" if result.replacements else "Activity"
            self.add_replacement_row(ReplacementRow(
                section=section,
                label=label + ":" if label and not label.endswith(":") else label,
                occurrence=occurrence,
                english_content=result.original_text,
                replaced_spanish=result.processed_text,
                replacement_source=source,
            ))

    def generate(self, output_path: str = None) -> str:
        """Generate the Excel report. Returns the output file path."""
        if not output_path:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            base = os.path.splitext(self.file_name)[0] if self.file_name else "report"
            output_path = os.path.join(REPORTS_DIR, f"{base}_verification_report.xlsx")

        wb = openpyxl.Workbook()

        # ── Sheet 1: Label Verification ───────────────────────────────────────
        ws1 = wb.active
        ws1.title = "Label Verification"
        self._build_label_verification(ws1)

        # ── Sheet 2: Common Replacements ──────────────────────────────────────
        ws2 = wb.create_sheet("Common Replacements")
        self._build_common_replacements(ws2)

        wb.save(output_path)
        logger.info(f"Verification report saved: {output_path}")
        return output_path

    def _build_label_verification(self, ws):
        # ── Summary block ─────────────────────────────────────────────────────
        matched    = sum(1 for r in self.report_rows if "Translated" in r.status)
        mismatched = sum(1 for r in self.report_rows if "Untranslated" in r.status)
        labels     = len(set(r.label for r in self.report_rows))

        _header_row(ws, 1,  "Verification Summary", None)
        ws["A1"].fill = SECTION_FILL
        ws["A1"].font = WHITE_BOLD

        _header_row(ws, 2,  "File Name",        self.file_name)
        _header_row(ws, 3,  "Activity Type",    self.activity_type)
        _header_row(ws, 4,  "Label Template",   self.label_template)
        _header_row(ws, 5,  "Generated At",     self.generated_at)
        _header_row(ws, 6,  "Total Report Rows", len(self.report_rows))
        _header_row(ws, 7,  "Matched Rows",      matched)
        _header_row(ws, 8,  "Mismatched Rows",   mismatched)
        _header_row(ws, 9,  "Labels Compared",   labels)
        _header_row(ws, 10, "Labels With Count Discrepancy", 0)
        _header_row(ws, 11, "Rows Skipped - Count Discrepancy", 0)
        _header_row(ws, 12, "Rows Skipped - No Reference Terms", 0)
        _header_row(ws, 13, "Count Discrepancy Details", "")
        _header_row(ws, 14, "Report Note",
                    "Auto-generated by Translation Target Detection Engine.")

        # Blank separator
        ws.row_dimensions[15].height = 8

        # ── Column headers ────────────────────────────────────────────────────
        headers = ["Section", "Label", "Occurrence", "English Value",
                   "Spanish Value", "English Words", "Spanish Reference Words", "Status"]
        _col_header(ws, 16, headers)

        # ── Data rows ─────────────────────────────────────────────────────────
        for i, row in enumerate(self.report_rows):
            r = 17 + i
            fill = MATCH_FILL if "Translated" in row.status else (
                   SKIP_FILL if "Skipped" in row.status else MISMATCH_FILL)
            data = [row.section, row.label, row.occurrence,
                    row.english_value, row.spanish_value,
                    row.english_ref_words, row.spanish_ref_words, row.status]
            for ci, val in enumerate(data, 1):
                cell = ws.cell(r, ci, val)
                cell.fill = fill
                cell.alignment = Alignment(wrap_text=True, vertical="top")

        _set_col_widths(ws, {1: 14, 2: 28, 3: 12, 4: 50, 5: 50,
                              6: 30, 7: 30, 8: 35})
        ws.freeze_panes = "A17"

    def _build_common_replacements(self, ws):
        # ── Summary block ─────────────────────────────────────────────────────
        ws["A1"] = "Common Replacements Summary"
        ws["A1"].fill = SECTION_FILL
        ws["A1"].font = WHITE_BOLD

        _header_row(ws, 2, "File Name",          self.file_name)
        _header_row(ws, 3, "Activity Type",       self.activity_type)
        _header_row(ws, 4, "Generated At",        self.generated_at)
        _header_row(ws, 5, "Total Replacements",  len(self.replacement_rows))
        _header_row(ws, 6, "Sheet Note",
                    "Records Spanish-section label values where English terms "
                    "were replaced with Spanish equivalents before auditing.")

        ws.row_dimensions[7].height = 8

        headers = ["Section", "Label", "Occurrence", "English Content",
                   "Replaced Spanish Content", "Replacement Source"]
        _col_header(ws, 8, headers)

        for i, row in enumerate(self.replacement_rows):
            r = 9 + i
            fill = ROW_FILL_A if i % 2 == 0 else ROW_FILL_B
            data = [row.section, row.label, row.occurrence,
                    row.english_content, row.replaced_spanish,
                    row.replacement_source]
            for ci, val in enumerate(data, 1):
                cell = ws.cell(r, ci, val)
                cell.fill = fill
                cell.alignment = Alignment(wrap_text=True, vertical="top")

        _set_col_widths(ws, {1: 14, 2: 28, 3: 12, 4: 55, 5: 55, 6: 20})
        ws.freeze_panes = "A9"
