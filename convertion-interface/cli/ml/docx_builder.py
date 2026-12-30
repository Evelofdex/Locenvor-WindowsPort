"""Compile DocumentIR into a clean, editable DOCX via python-docx + lxml OOXML."""

from __future__ import annotations

import io
import re
from pathlib import Path

from .schema import BandIR, BlockIR, DocumentIR, LineIR, PageIR, SpanIR, TableIR

_ALIGN_MAP = {
    "left": "LEFT",
    "center": "CENTER",
    "right": "RIGHT",
    "justify": "JUSTIFY",
}

_PAGE_NUM_ONLY_RE = re.compile(r"^\s*\d{1,4}\s*$")
_PAGE_X_OF_Y_RE = re.compile(r"^\s*page\s+\d+\s+of\s+\d+\s*$", re.IGNORECASE)


def _pt_to_twips(pt: float) -> int:
    return max(0, int(round(pt * 20.0)))


def _set_section_cols(section, num_cols: int, col_widths_pt: list[float] | None = None, gutter_pt: float = 14.0, printable_pt: float | None = None) -> None:
    """Configure OOXML <w:cols> on a section (LibreOffice & MS Word compatible)."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    sectPr = section._sectPr
    existing = sectPr.find(qn("w:cols"))
    if existing is not None:
        sectPr.remove(existing)

    cols = OxmlElement("w:cols")
    if num_cols <= 1:
        cols.set(qn("w:num"), "1")
        cols.set(qn("w:space"), str(_pt_to_twips(36.0)))
        sectPr.append(cols)
        return

    cols.set(qn("w:num"), str(num_cols))
    space_twips = _pt_to_twips(max(8.0, min(28.0, gutter_pt)))
    avail_twips = _pt_to_twips(printable_pt) if printable_pt else _pt_to_twips(500.0)

    if col_widths_pt and len(col_widths_pt) == num_cols:
        total_w = sum(col_widths_pt) or 1.0
        target_sum = max(200, avail_twips - space_twips * (num_cols - 1))
        widths_twips = [max(100, int(round(w / total_w * target_sum))) for w in col_widths_pt]
        # Fix rounding residual
        widths_twips[-1] = max(100, target_sum - sum(widths_twips[:-1]))
    else:
        each = max(100, (avail_twips - space_twips * (num_cols - 1)) // num_cols)
        widths_twips = [each] * num_cols

    cols.set(qn("w:equalWidth"), "0")
    cols.set(qn("w:space"), str(space_twips))
    for i, w_tw in enumerate(widths_twips):
        col_el = OxmlElement("w:col")
        col_el.set(qn("w:w"), str(w_tw))
        col_el.set(qn("w:space"), str(space_twips if i < num_cols - 1 else 0))
        cols.append(col_el)

    sectPr.append(cols)


def _apply_section_geometry(section, page: PageIR) -> None:
    from docx.enum.section import WD_ORIENT
    from docx.shared import Pt

    section.orientation = WD_ORIENT.LANDSCAPE if page.width_pt > page.height_pt else WD_ORIENT.PORTRAIT
    section.page_width = Pt(page.width_pt)
    section.page_height = Pt(page.height_pt)
    section.left_margin = Pt(page.margin_left_pt)
    section.right_margin = Pt(page.margin_right_pt)
    section.top_margin = Pt(page.margin_top_pt)
    section.bottom_margin = Pt(page.margin_bottom_pt)
    section.header_distance = Pt(max(12.0, min(20.0, page.margin_top_pt * 0.45)))
    section.footer_distance = Pt(max(12.0, min(20.0, page.margin_bottom_pt * 0.45)))


def _add_xml_field(paragraph, field_name: str, font_name: str = "Times New Roman", font_size: float = 8.5) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt

    r_begin = paragraph.add_run()
    r_begin.font.name = font_name
    r_begin.font.size = Pt(font_size)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin._r.append(fld_begin)

    r_instr = paragraph.add_run()
    r_instr.font.name = font_name
    r_instr.font.size = Pt(font_size)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_name} "
    r_instr._r.append(instr)

    r_sep = paragraph.add_run()
    r_sep.font.name = font_name
    r_sep.font.size = Pt(font_size)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld_sep)

    r_val = paragraph.add_run("1")
    r_val.font.name = font_name
    r_val.font.size = Pt(font_size)

    r_end = paragraph.add_run()
    r_end.font.name = font_name
    r_end.font.size = Pt(font_size)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)


def _set_run_font(run, font_name: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def _set_outline_level(paragraph, level: int) -> None:
    """Tag paragraph with OOXML outlineLvl (0-based) without clobbering visual font styles."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    clamped = max(0, min(8, level - 1))
    pPr = paragraph._p.get_or_add_pPr()
    existing = pPr.find(qn("w:outlineLvl"))
    if existing is not None:
        pPr.remove(existing)
    el = OxmlElement("w:outlineLvl")
    el.set(qn("w:val"), str(clamped))
    pPr.append(el)


def _emit_span(paragraph, sp: SpanIR, safe_on_white: bool = True) -> None:
    from docx.shared import Pt, RGBColor

    run = paragraph.add_run(sp.text)
    _set_run_font(run, sp.font)
    run.font.size = Pt(max(6.0, min(48.0, sp.size)))
    run.bold = sp.bold
    run.italic = sp.italic
    if sp.superscript:
        run.font.superscript = True
    elif sp.subscript:
        run.font.subscript = True

    color = sp.color
    if color is not None:
        r, g, b = color
        # Avoid invisible white text on unshaded white Word page background (e.g. flyer banners)
        if safe_on_white and r >= 245 and g >= 245 and b >= 245:
            color = (15, 39, 71)
        run.font.color.rgb = RGBColor(*color)


def _lines_text(lines: list[LineIR]) -> str:
    return " ".join("".join(s.text for s in ln.spans).strip() for ln in lines).strip()


def _populate_header_footer(container, blocks: list[BlockIR], is_footer: bool) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    container.is_linked_to_previous = False
    p = container.paragraphs[0]
    p.text = ""
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)

    if not blocks:
        return

    # Single combined header/footer line if multiple header fragments exist (e.g. left title + right code)
    joined = "    |    ".join(_lines_text(b.lines) for b in blocks if _lines_text(b.lines)).strip()
    if not joined:
        return

    if is_footer and _PAGE_NUM_ONLY_RE.match(joined):
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_xml_field(p, "PAGE", font_name="Times New Roman", font_size=8.5)
        return

    if is_footer and _PAGE_X_OF_Y_RE.match(joined):
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p.add_run("Page ")
        _set_run_font(r1, "Arial")
        r1.font.size = Pt(8.0)
        _add_xml_field(p, "PAGE", font_name="Arial", font_size=8.0)
        r2 = p.add_run(" of ")
        _set_run_font(r2, "Arial")
        r2.font.size = Pt(8.0)
        _add_xml_field(p, "NUMPAGES", font_name="Arial", font_size=8.0)
        return

    if len(blocks) == 1:
        b = blocks[0]
        p.alignment = getattr(WD_ALIGN_PARAGRAPH, _ALIGN_MAP.get(b.align, "LEFT"))
        for ln in b.lines:
            for sp in ln.spans:
                _emit_span(p, sp)
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for i, b in enumerate(blocks):
            if i > 0:
                sep = p.add_run("    —    ")
                _set_run_font(sep, "Arial")
                sep.font.size = Pt(7.5)
            for ln in b.lines:
                for sp in ln.spans:
                    _emit_span(p, sp)


def _should_join_without_space(prev_text: str, next_text: str) -> bool:
    if not prev_text or not next_text:
        return True
    p = prev_text.rstrip()
    n = next_text.lstrip()
    if not p or not n:
        return True
    # Soft word-break hyphenation (lowercase letter on both sides)
    if p.endswith("-") and len(p) >= 2 and p[-2].islower() and n[0].islower():
        return True
    return False


def _add_text_block(doc, block: BlockIR, col_width_pt: float, compact: bool = False) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    p = doc.add_paragraph()
    p.alignment = getattr(WD_ALIGN_PARAGRAPH, _ALIGN_MAP.get(block.align, "LEFT"))
    pf = p.paragraph_format
    pf.space_before = Pt(block.space_before_pt * (0.7 if compact else 1.0))
    pf.space_after = Pt(block.space_after_pt * (0.7 if compact else 1.0))
    if compact and block.kind in {"paragraph", "list_item", "footnote"}:
        pf.line_spacing = 0.96
    else:
        pf.line_spacing = 1.02 if block.kind in {"paragraph", "list_item", "footnote"} else 1.0
    pf.keep_with_next = block.keep_with_next

    if block.left_indent_pt > 0:
        pf.left_indent = Pt(min(block.left_indent_pt, col_width_pt * 0.35))
    if abs(block.first_line_indent_pt) > 0.5:
        pf.first_line_indent = Pt(block.first_line_indent_pt)

    if block.kind == "heading" and block.header_level > 0:
        _set_outline_level(p, block.header_level)

    # Emit lines with smart soft-wrap joining
    for li, ln in enumerate(block.lines):
        if li > 0:
            prev_ln = block.lines[li - 1]
            prev_txt = "".join(s.text for s in prev_ln.spans)
            cur_txt = "".join(s.text for s in ln.spans)
            if prev_ln.hard_break_after:
                p.add_run().add_break()
            elif _should_join_without_space(prev_txt, cur_txt):
                # Strip trailing hyphen for soft word-break joins
                if p.runs and p.runs[-1].text.rstrip().endswith("-"):
                    p.runs[-1].text = p.runs[-1].text.rstrip()[:-1]
            else:
                if not prev_txt.endswith((" ", "\t")) and not cur_txt.startswith((" ", "\t")):
                    p.add_run(" ")

        for sp in ln.spans:
            _emit_span(p, sp)

    # Right-side equation number tag on formulas
    if block.kind == "formula" and block.eq_number:
        eq_run = p.add_run(f"   {block.eq_number}")
        _set_run_font(eq_run, "Times New Roman")
        base_size = block.lines[0].spans[0].size if (block.lines and block.lines[0].spans) else 9.5
        eq_run.font.size = Pt(max(7.5, min(11.0, base_size)))


def _add_picture_block(doc, block: BlockIR, col_width_pt: float) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    if not block.image_bytes:
        return

    max_w = max(40.0, col_width_pt - 2.0)
    target_w = min(block.image_width_pt, max_w)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(block.space_before_pt)
    p.paragraph_format.space_after = Pt(block.space_after_pt)
    p.paragraph_format.keep_with_next = block.keep_with_next
    run = p.add_run()
    run.add_picture(io.BytesIO(block.image_bytes), width=Pt(target_w))


def _set_table_borders(table, has_borders: bool) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)

    borders = OxmlElement("w:tblBorders")
    if has_borders:
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "4")
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "BFBFBF")
            borders.append(el)
    else:
        for side in ("top", "bottom"):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "6")
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "444444")
            borders.append(el)
        for side in ("left", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:val"), "none")
            borders.append(el)
    tblPr.append(borders)


def _set_cell_shading(cell, hex_color: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:shd"))
    if existing is not None:
        tcPr.remove(existing)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color.lstrip("#"))
    tcPr.append(shd)


def _set_cell_margins(cell, top_dxa: int = 32, bottom_dxa: int = 32, left_dxa: int = 56, right_dxa: int = 56) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:tcMar"))
    if existing is not None:
        tcPr.remove(existing)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top_dxa), ("bottom", bottom_dxa), ("left", left_dxa), ("right", right_dxa)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        tcMar.append(el)
    tcPr.append(tcMar)


def _set_table_fixed_layout(table, widths_twips: list[int]) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tblPr = table._tbl.tblPr
    total_twips = sum(widths_twips)

    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total_twips))
    tblW.set(qn("w:type"), "dxa")

    tblLayout = tblPr.find(qn("w:tblLayout"))
    if tblLayout is None:
        tblLayout = OxmlElement("w:tblLayout")
        tblPr.append(tblLayout)
    tblLayout.set(qn("w:type"), "fixed")

    # Update tblGrid
    tblGrid = table._tbl.find(qn("w:tblGrid"))
    if tblGrid is not None:
        for child in list(tblGrid):
            tblGrid.remove(child)
        for w_tw in widths_twips:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(w_tw))
            tblGrid.append(gc)


def _add_table_block(doc, block: BlockIR, col_width_pt: float) -> None:
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor

    tir: TableIR | None = block.table
    if tir is None or tir.rows <= 0 or tir.cols <= 0:
        return

    table = doc.add_table(rows=tir.rows, cols=tir.cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    # Scale column widths strictly to fit inside available column width
    avail_pt = max(60.0, col_width_pt - 2.0)
    raw_widths = list(tir.col_widths_pt) if len(tir.col_widths_pt) == tir.cols else [avail_pt / tir.cols] * tir.cols
    sum_raw = sum(raw_widths) or 1.0
    widths_pt = [w / sum_raw * avail_pt for w in raw_widths]
    widths_twips = [max(240, int(round(w * 20.0))) for w in widths_pt]
    avail_twips = _pt_to_twips(avail_pt)
    if sum(widths_twips) > avail_twips and len(widths_twips) > 0:
        scale = avail_twips / sum(widths_twips)
        widths_twips = [max(180, int(round(w * scale))) for w in widths_twips]

    _set_table_fixed_layout(table, widths_twips)
    _set_table_borders(table, tir.has_borders)

    # Mark header rows + cantSplit on all rows
    for r_i, tr in enumerate(table.rows):
        trPr = tr._tr.get_or_add_trPr()
        if r_i < tir.header_rows:
            if trPr.find(qn("w:tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        for c_i, cell in enumerate(tr.cells):
            _set_cell_margins(cell, top_dxa=14, bottom_dxa=14, left_dxa=32, right_dxa=32)
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(widths_twips[c_i]))
            tcW.set(qn("w:type"), "dxa")

    # Apply merges & populate cells
    merged_skip: set[tuple[int, int]] = set()
    for c_ir in tir.cells:
        r0, c0 = c_ir.row, c_ir.col
        if r0 >= tir.rows or c0 >= tir.cols or (r0, c0) in merged_skip:
            continue
        r1 = min(tir.rows - 1, r0 + max(1, c_ir.rowspan) - 1)
        c1 = min(tir.cols - 1, c0 + max(1, c_ir.colspan) - 1)
        target_cell = table.cell(r0, c0)
        if r1 > r0 or c1 > c0:
            try:
                target_cell = target_cell.merge(table.cell(r1, c1))
                for rr in range(r0, r1 + 1):
                    for cc in range(c0, c1 + 1):
                        if (rr, cc) != (r0, c0):
                            merged_skip.add((rr, cc))
            except Exception:
                pass

        if c_ir.bg_hex:
            _set_cell_shading(target_cell, c_ir.bg_hex)

        p = target_cell.paragraphs[0]
        p.text = ""
        p.alignment = getattr(WD_ALIGN_PARAGRAPH, _ALIGN_MAP.get(c_ir.align, "LEFT"))
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05

        font_sz = c_ir.font_size if c_ir.font_size else (7.0 if tir.cols >= 9 else 7.5 if avail_pt < 280 else 8.5)
        font_sz = max(6.0, min(9.5, font_sz if avail_pt >= 280 else min(font_sz, 7.6)))
        run = p.add_run(c_ir.text)
        _set_run_font(run, c_ir.font_name or "Arial")
        run.font.size = Pt(font_sz)
        run.bold = c_ir.bold
        if c_ir.text_color is not None:
            run.font.color.rgb = RGBColor(*c_ir.text_color)

    # Minimal spacer paragraph after table (1pt so it doesn't eat vertical space)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(min(3.0, block.space_after_pt))
    sp.paragraph_format.line_spacing = Pt(1.5)
    sp_r = sp.add_run("")
    sp_r.font.size = Pt(1)


def _emit_blocks(doc, blocks: list[BlockIR], col_width_pt: float, compact: bool = False) -> None:
    for block in blocks:
        if block.kind == "picture":
            _add_picture_block(doc, block, col_width_pt)
        elif block.kind == "table":
            _add_table_block(doc, block, col_width_pt)
        else:
            _add_text_block(doc, block, col_width_pt, compact=compact)


def build_docx(doc_ir: DocumentIR, dest: Path) -> Path:
    """Compile DocumentIR into a DOCX file at dest."""
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.text import WD_BREAK
    from docx.shared import Pt

    doc = Document()

    # Reset Normal style to clean neutral baseline
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(2)

    if not doc_ir.pages:
        dest.parent.mkdir(parents=True, exist_ok=True)
        doc.save(dest)
        return dest

    current_section = doc.sections[0]
    _apply_section_geometry(current_section, doc_ir.pages[0])
    current_cols = 1
    first_band_written = False

    def _band_sig(page: PageIR) -> tuple[str, str]:
        ht = "|".join(_lines_text(b.lines) for b in page.headers)
        ft = "|".join(_lines_text(b.lines) for b in page.footers)
        return ht, ft

    last_hf_sig: tuple[str, str] | None = None

    for p_idx, page in enumerate(doc_ir.pages):
        printable_pt = max(120.0, page.width_pt - page.margin_left_pt - page.margin_right_pt)
        hf_sig = _band_sig(page)

        if p_idx > 0:
            prev_page = doc_ir.pages[p_idx - 1]
            same_size = (
                abs(prev_page.width_pt - page.width_pt) < 5.0
                and abs(prev_page.height_pt - page.height_pt) < 5.0
            )
            first_cols = page.bands[0].columns if page.bands else 1
            if not same_size or hf_sig != last_hf_sig or current_cols != first_cols:
                current_section = doc.add_section(WD_SECTION.NEW_PAGE)
                _apply_section_geometry(current_section, page)
                current_cols = first_cols
                first_band_written = False
            else:
                # Same page geometry, columns, and headers/footers: explicit page break
                br_p = doc.add_paragraph()
                br_p.paragraph_format.space_before = Pt(0)
                br_p.paragraph_format.space_after = Pt(0)
                br_p.add_run().add_break(WD_BREAK.PAGE)
                first_band_written = True

        # Set header/footer whenever it changes (or on first page)
        if p_idx == 0 or hf_sig != last_hf_sig:
            _populate_header_footer(current_section.header, page.headers, is_footer=False)
            _populate_header_footer(current_section.footer, page.footers, is_footer=True)
            last_hf_sig = hf_sig

        if not page.bands:
            continue

        for b_idx, band in enumerate(page.bands):
            if b_idx == 0 and not first_band_written:
                if band.columns == 2:
                    _set_section_cols(current_section, 2, band.col_widths_pt, band.gutter_pt, printable_pt)
                else:
                    _set_section_cols(current_section, 1)
                current_cols = band.columns
                first_band_written = True
            elif b_idx > 0:
                # Transition between 1-col and 2-col bands on the SAME page via CONTINUOUS section
                current_section = doc.add_section(WD_SECTION.CONTINUOUS)
                _apply_section_geometry(current_section, page)
                # Link headers/footers on intra-page continuous breaks
                current_section.header.is_linked_to_previous = True
                current_section.footer.is_linked_to_previous = True
                if band.columns == 2:
                    _set_section_cols(current_section, 2, band.col_widths_pt, band.gutter_pt, printable_pt)
                else:
                    _set_section_cols(current_section, 1)
                current_cols = band.columns

            if band.columns == 2:
                # Scale column widths strictly to printable width
                tot = sum(band.col_widths_pt) or 1.0
                avail_cols = max(100.0, printable_pt - max(8.0, min(28.0, band.gutter_pt)))
                lw = band.col_widths_pt[0] / tot * avail_cols if len(band.col_widths_pt) == 2 else avail_cols * 0.5
                rw = avail_cols - lw

                _emit_blocks(doc, band.left_blocks, lw, compact=True)
                if band.right_blocks:
                    # Emit WD_BREAK.COLUMN (NEVER WD_SECTION.NEW_COLUMN — LibreOffice turns that into a page break!)
                    col_br = doc.add_paragraph()
                    col_br.paragraph_format.space_before = Pt(0)
                    col_br.paragraph_format.space_after = Pt(0)
                    col_br.paragraph_format.line_spacing = Pt(1)
                    col_br.add_run().add_break(WD_BREAK.COLUMN)
                    _emit_blocks(doc, band.right_blocks, rw, compact=True)
            else:
                _emit_blocks(doc, band.left_blocks, printable_pt, compact=False)

    dest.parent.mkdir(parents=True, exist_ok=True)
    doc.save(dest)
    return dest
