"""Typed intermediate representation (IR) for the hybrid ML PDF -> DOCX pipeline."""

from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class SpanIR:
    text: str
    font: str = "Times New Roman"
    size: float = 10.0
    color: tuple[int, int, int] | None = None
    bold: bool = False
    italic: bool = False
    superscript: bool = False
    subscript: bool = False
    monospace: bool = False


@dataclass
class LineIR:
    bbox: tuple[float, float, float, float]
    spans: list[SpanIR] = field(default_factory=list)
    hard_break_after: bool = False


@dataclass
class TableCellIR:
    text: str
    row: int
    col: int
    rowspan: int = 1
    colspan: int = 1
    bg_hex: str | None = None
    text_color: tuple[int, int, int] | None = None
    bold: bool = False
    font_name: str | None = None
    font_size: float | None = None
    align: str = "left"
    spans: list[SpanIR] = field(default_factory=list)


@dataclass
class TableIR:
    rows: int
    cols: int
    cells: list[TableCellIR] = field(default_factory=list)
    col_widths_pt: list[float] = field(default_factory=list)
    has_borders: bool = True
    header_rows: int = 1


@dataclass
class BlockIR:
    kind: str  # heading, paragraph, list_item, table, picture, caption, formula, footnote, header, footer
    bbox: tuple[float, float, float, float]
    header_level: int = 0
    lines: list[LineIR] = field(default_factory=list)
    align: str = "left"  # left, center, right, justify
    left_indent_pt: float = 0.0
    right_indent_pt: float = 0.0
    first_line_indent_pt: float = 0.0
    space_before_pt: float = 0.0
    space_after_pt: float = 4.0
    line_spacing: float | None = None
    keep_with_next: bool = False
    bg_hex: str | None = None
    table: TableIR | None = None
    image_bytes: bytes | None = None
    image_width_pt: float = 0.0
    image_height_pt: float = 0.0
    eq_number: str | None = None


@dataclass
class BandIR:
    columns: int  # 1 or 2
    y0: float
    y1: float
    col_widths_pt: list[float] = field(default_factory=list)
    col_bounds_pt: list[tuple[float, float]] = field(default_factory=list)
    gutter_pt: float = 14.0
    left_blocks: list[BlockIR] = field(default_factory=list)
    right_blocks: list[BlockIR] = field(default_factory=list)


@dataclass
class PageIR:
    page_num: int
    width_pt: float
    height_pt: float
    margin_left_pt: float = 45.0
    margin_right_pt: float = 45.0
    margin_top_pt: float = 42.0
    margin_bottom_pt: float = 42.0
    headers: list[BlockIR] = field(default_factory=list)
    footers: list[BlockIR] = field(default_factory=list)
    bands: list[BandIR] = field(default_factory=list)
    is_scanned: bool = False


@dataclass
class DocumentIR:
    pages: list[PageIR] = field(default_factory=list)
