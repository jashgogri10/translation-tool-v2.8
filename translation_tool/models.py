"""
models.py
---------
Canonical Internal Representation (IR) for the Translation Target Detection Engine.
All SOP logic and highlighting operates on these structures — never directly on python-docx objects.
"""

from dataclasses import dataclass, field
from typing import Any, Optional


@dataclass
class RunNode:
    """Represents a single Word run inside a paragraph."""
    text: str
    bold: Optional[bool] = None
    italic: Optional[bool] = None
    underline: Optional[bool] = None
    font_color: Optional[str] = None       # hex string e.g. "0000FF"
    highlight_color: Optional[str] = None  # existing highlight
    is_hyperlink: bool = False
    style_name: Optional[str] = None
    run_ref: Any = None                    # reference to python-docx Run object
    run_element: Any = None               # reference to lxml element


@dataclass
class TextRange:
    """A character-level range within a reconstructed paragraph string."""
    start: int
    end: int
    label: str = ""   # which field label triggered this range


@dataclass
class ParagraphNode:
    """Represents a single paragraph inside a cell."""
    runs: list = field(default_factory=list)          # list[RunNode]
    style_name: Optional[str] = None
    paragraph_ref: Any = None                          # python-docx Paragraph
    paragraph_element: Any = None                      # lxml element
    is_hyperlink_container: bool = False

    def full_text(self) -> str:
        """Reconstruct full text of this paragraph from all runs."""
        return "".join(r.text for r in self.runs)


@dataclass
class CellNode:
    """Represents a single table cell."""
    paragraphs: list = field(default_factory=list)    # list[ParagraphNode]
    shading_fill: Optional[str] = None                # hex fill e.g. "D8E4BC"
    is_green: bool = False
    row_idx: int = 0
    col_idx: int = 0
    cell_ref: Any = None                               # python-docx Cell
    cell_element: Any = None                          # lxml element


@dataclass
class RowNode:
    """Represents a single table row."""
    cells: list = field(default_factory=list)         # list[CellNode]
    row_idx: int = 0
    row_ref: Any = None


@dataclass
class TableNode:
    """Represents a full table."""
    rows: list = field(default_factory=list)          # list[RowNode]
    table_idx: int = 0
    table_ref: Any = None
    nested_in: Optional[int] = None                   # parent table index if nested


@dataclass
class DocumentModel:
    """Top-level document representation."""
    tables: list = field(default_factory=list)        # list[TableNode]
    source_path: str = ""
