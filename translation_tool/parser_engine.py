"""
parser_engine.py — DOCX structural traversal (iterative, no recursion).
Fixed Issue 8: converted recursive nested-table traversal to iterative stack.
"""

import logging
from typing import Optional, List
from collections import deque

from docx import Document
from docx.oxml.ns import qn

from models import (
    DocumentModel, TableNode, RowNode, CellNode,
    ParagraphNode, RunNode
)

logger = logging.getLogger(__name__)


def _get_cell_shading(cell) -> Optional[str]:
    try:
        tcPr = cell._tc.find(qn("w:tcPr"))
        if tcPr is None: return None
        shd  = tcPr.find(qn("w:shd"))
        if shd is None: return None
        fill = shd.get(qn("w:fill"))
        if fill and fill.upper() not in ("", "AUTO", "FFFFFF", "000000"):
            return fill.upper()
        return None
    except Exception: return None


def _get_run_color(run) -> Optional[str]:
    try:
        rPr = run._r.find(qn("w:rPr"))
        if rPr is None: return None
        col = rPr.find(qn("w:color"))
        if col is None: return None
        val = col.get(qn("w:val"))
        if val and val.upper() not in ("AUTO", "000000", ""):
            return val.upper()
        return None
    except Exception: return None


def _is_run_in_hyperlink(run) -> bool:
    try:
        parent = run._r.getparent()
        while parent is not None:
            if parent.tag == qn("w:hyperlink"):
                return True
            parent = parent.getparent()
        return False
    except Exception: return False


def _get_style_name(obj) -> Optional[str]:
    try:
        return obj.style.name if hasattr(obj, "style") and obj.style else None
    except Exception: return None


def _parse_run(run) -> RunNode:
    return RunNode(
        text=run.text or "",
        bold=run.bold,
        italic=run.italic,
        underline=run.underline,
        font_color=_get_run_color(run),
        is_hyperlink=_is_run_in_hyperlink(run),
        run_ref=run,
        run_element=run._r,
    )


def _parse_paragraph(paragraph) -> ParagraphNode:
    style_name = _get_style_name(paragraph)
    runs = []
    is_hyperlink_container = False

    for child in paragraph._p:
        if child.tag == qn("w:hyperlink"):
            is_hyperlink_container = True
            for r_el in child.findall(qn("w:r")):
                t_el = r_el.find(qn("w:t"))
                text = t_el.text if t_el is not None else ""
                runs.append(RunNode(
                    text=text, bold=None, italic=None, underline=None,
                    font_color=None, is_hyperlink=True,
                    run_ref=None, run_element=r_el,
                ))

    if not runs:
        for run in paragraph.runs:
            runs.append(_parse_run(run))

    return ParagraphNode(
        runs=runs,
        style_name=style_name,
        paragraph_ref=paragraph,
        paragraph_element=paragraph._p,
        is_hyperlink_container=is_hyperlink_container,
    )


def _parse_cell(cell, row_idx: int, col_idx: int,
                sop_green_shades: set,
                inherit_green: bool = False) -> CellNode:
    shading  = _get_cell_shading(cell)
    is_green = inherit_green or (
        shading is not None and shading.upper() in sop_green_shades
    )
    paragraphs = [_parse_paragraph(p) for p in cell.paragraphs]
    return CellNode(
        paragraphs=paragraphs,
        shading_fill=shading,
        is_green=is_green,
        row_idx=row_idx,
        col_idx=col_idx,
        cell_ref=cell,
        cell_element=cell._tc,
    )


def parse_document(docx_path: str, sop_green_shades: set):
    """
    Load and parse DOCX into DocumentModel IR.
    Uses an ITERATIVE stack to traverse nested tables — no recursion limit issues.
    """
    logger.info(f"Parsing: {docx_path}")
    doc   = Document(docx_path)
    model = DocumentModel(source_path=docx_path)

    table_counter = [0]

    # Stack items: (table_object, nested_in_idx, parent_is_green)
    # Process in order using a deque (FIFO so top-level tables come first)
    queue = deque()
    for tbl in doc.tables:
        queue.append((tbl, None, False))

    while queue:
        table, nested_in, parent_is_green = queue.popleft()

        idx = table_counter[0]
        table_counter[0] += 1

        tnode = TableNode(table_idx=idx, table_ref=table, nested_in=nested_in)

        seen_tc = set()
        for row_idx, row in enumerate(table.rows):
            row_node = RowNode(row_idx=row_idx, row_ref=row)
            seen_row = set()

            for col_idx, cell in enumerate(row.cells):
                tc_id = id(cell._tc)
                if tc_id in seen_row: continue
                seen_row.add(tc_id)

                cnode = _parse_cell(
                    cell, row_idx, col_idx, sop_green_shades,
                    inherit_green=parent_is_green,
                )
                row_node.cells.append(cnode)

                # Queue nested tables (iterative, not recursive)
                cell_shading  = _get_cell_shading(cell)
                cell_is_green = parent_is_green or (
                    cell_shading is not None and
                    cell_shading.upper() in sop_green_shades
                )
                if tc_id not in seen_tc:
                    seen_tc.add(tc_id)
                    for nested_tbl in cell.tables:
                        queue.append((nested_tbl, idx, cell_is_green))

            tnode.rows.append(row_node)

        model.tables.append(tnode)

    logger.info(f"Parsed {len(model.tables)} tables (iterative).")
    return model, doc
