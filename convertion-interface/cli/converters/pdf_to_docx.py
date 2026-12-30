"""Convert digital (or OCR-ed) PDF to editable DOCX with bullet cleanup."""

from __future__ import annotations

import contextlib
import re
from pathlib import Path

_SYMBOL_BULLET_MAP = {
    "\uf0a7": "▪",  # Wingdings square bullet
    "\uf0b7": "•",  # Symbol round bullet
    "\uf076": "❖",  # Wingdings diamond bullet
    "\uf0d8": "➢",  # Wingdings arrow bullet
    "\uf0fc": "✓",  # Wingdings checkmark
}

_WINGDINGS_ASCII_MAP = {
    "§": "▪",
    "n": "▪",
    "l": "▪",
    "q": "▪",
    "v": "❖",
    "ü": "✓",
}

_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _run_font_name(run) -> str:
    """Return the effective font name of a python-docx run (falling back to XML rFonts)."""
    if run.font.name:
        return run.font.name
    rPr = run._r.find(f"{_W_NS}rPr")
    if rPr is not None:
        rFonts = rPr.find(f"{_W_NS}rFonts")
        if rFonts is not None:
            return (
                rFonts.get(f"{_W_NS}ascii")
                or rFonts.get(f"{_W_NS}hAnsi")
                or rFonts.get(f"{_W_NS}cs")
                or ""
            )
    return ""


def _next_nonempty_run(runs, start_idx: int):
    for j in range(start_idx + 1, len(runs)):
        if runs[j].text:
            return runs[j]
    return None


def cleanup_docx_bullets(docx_path: Path) -> None:
    """Fix common Wingdings/Symbol/Courier font bullet artifacts after pdf2docx conversion."""
    from docx import Document

    doc = Document(docx_path)
    changed = False
    section_bullet_re = re.compile(r"(^|\n)([ \t]*)§(?=\s|$)")

    def _clean_paragraphs(paragraphs) -> None:
        nonlocal changed
        for para in paragraphs:
            runs = list(para.runs)
            at_line_start = True
            at_bullet_pos = True
            for idx, run in enumerate(runs):
                text = run.text
                if not text:
                    continue

                new_text = text
                converted_bullet = False
                font_name = _run_font_name(run)
                font_low = font_name.lower()
                stripped = text.strip()
                next_run = _next_nonempty_run(runs, idx)

                # 1. Font-aware bullet glyphs (Courier 'o', Wingdings/Symbol ASCII bullets)
                if at_bullet_pos and stripped == "o" and "courier" in font_low:
                    next_font = _run_font_name(next_run) if next_run is not None else ""
                    if next_run is not None and "courier" not in next_font.lower():
                        leading = text[: len(text) - len(text.lstrip())]
                        trailing = text[len(text.rstrip()) :]
                        new_text = f"{leading}○{trailing}"
                        run.font.name = next_font or "Arial"
                        converted_bullet = True
                        changed = True
                elif at_bullet_pos and "wingdings" in font_low and stripped in _WINGDINGS_ASCII_MAP:
                    leading = text[: len(text) - len(text.lstrip())]
                    trailing = text[len(text.rstrip()) :]
                    next_font = _run_font_name(next_run) if next_run is not None else ""
                    new_text = f"{leading}{_WINGDINGS_ASCII_MAP[stripped]}{trailing}"
                    run.font.name = (
                        next_font if next_font and "wingdings" not in next_font.lower() else "Arial"
                    )
                    converted_bullet = True
                    changed = True
                elif at_bullet_pos and "symbol" in font_low and stripped == "·":
                    leading = text[: len(text) - len(text.lstrip())]
                    trailing = text[len(text.rstrip()) :]
                    new_text = f"{leading}•{trailing}"
                    converted_bullet = True
                    changed = True

                # 2. Private-use Unicode bullets & line-start section-sign bullets
                if not converted_bullet:
                    for bad, good in _SYMBOL_BULLET_MAP.items():
                        if bad in new_text:
                            new_text = new_text.replace(bad, good)
                            converted_bullet = True
                    if at_line_start:
                        new_text = section_bullet_re.sub(r"\1\2▪", new_text)
                    elif "\n" in new_text:
                        new_text = re.sub(r"\n([ \t]*)§(?=\s|$)", r"\n\1▪", new_text)

                # 3. Restore missing separator when pdf2docx dropped the space after a bullet
                if (
                    converted_bullet
                    and next_run is not None
                    and not new_text.endswith((" ", "\t", "\n"))
                    and not next_run.text.startswith((" ", "\t", "\n"))
                ):
                    new_text += "  "

                if new_text != text:
                    run.text = new_text
                    changed = True

                if "\n" in new_text:
                    tail = new_text.rsplit("\n", 1)[-1]
                    at_line_start = tail.strip() == ""
                    at_bullet_pos = tail.strip() == ""
                elif new_text.strip() == "":
                    if "\t" in new_text:
                        at_bullet_pos = True
                else:
                    at_line_start = False
                    at_bullet_pos = False

    _clean_paragraphs(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                _clean_paragraphs(cell.paragraphs)

    if changed:
        doc.save(docx_path)


def _span_raw_text(raw_span: dict) -> str:
    if raw_span.get("chars"):
        return "".join(c.get("c", "") for c in raw_span["chars"])
    return str(raw_span.get("text", ""))


def _two_primary_columns(cols, x0: float, x1: float):
    """Filter gutter noise (page numbers, vertical divider lines) to recover 2 main columns."""
    page_w = max(1.0, x1 - x0)
    mid_lo = x0 + 0.32 * page_w
    mid_hi = x0 + 0.68 * page_w

    kept = []
    for col in cols:
        cx0, _, cx1, _ = col.bbox
        cw = cx1 - cx0
        center = (cx0 + cx1) / 2.0
        if cw <= 12.0:
            continue
        if cw <= 24.0 and mid_lo <= center <= mid_hi:
            continue
        kept.append(col)

    if len(kept) == 2:
        kept.sort(key=lambda c: c.bbox[0])
        return kept
    return None


@contextlib.contextmanager
def _patched_pdf2docx():
    """
    Temporarily patch 3 known pdf2docx layout bugs strictly during cv.convert():
      1. Spans.restore drops standalone whitespace spans inside justified lines.
      2. RawPage.parse_section / _create_section drop the right column when a centered
         page number or vertical divider line creates a 3rd gutter "column".
      3. Section.make_docx emits WD_SECTION.NEW_COLUMN (which LibreOffice renders as a
         page break) instead of an OOXML column break (<w:br w:type="column"/>).
    """
    from docx.enum.text import WD_BREAK
    from docx.oxml.ns import qn
    from docx.shared import Pt
    from pdf2docx.common.Collection import Collection
    from pdf2docx.common.docx import set_columns
    from pdf2docx.image.ImagesExtractor import ImagesExtractor
    from pdf2docx.image.ImageSpan import ImageSpan
    from pdf2docx.layout.Column import Column
    from pdf2docx.layout.Section import Section
    from pdf2docx.page.RawPage import RawPage
    from pdf2docx.text.Spans import Spans
    from pdf2docx.text.TextSpan import TextSpan
    import pymupdf

    orig_spans_restore = Spans.restore
    orig_parse_section = RawPage.parse_section
    orig_create_section = RawPage._create_section
    orig_section_make_docx = Section.make_docx
    orig_extract_images = ImagesExtractor.extract_images

    def patched_spans_restore(self, raws: list):
        has_content = [
            ("image" in r) or bool(_span_raw_text(r).strip()) or bool(r.get("style"))
            for r in raws
        ]
        prev_was_ws = False
        for i, raw_span in enumerate(raws):
            if "image" in raw_span:
                span = ImageSpan(raw_span)
                prev_was_ws = False
            else:
                span = TextSpan(raw_span)
                if not span.text.strip() and not span.style:
                    has_prev = any(has_content[:i])
                    has_next = any(has_content[i + 1 :])
                    if has_prev and has_next and not prev_was_ws and span.text:
                        prev_was_ws = True
                    else:
                        span = None
                else:
                    prev_was_ws = False
            self.append(span)
        return self

    def patched_parse_section(self, **settings):
        X0, Y0, X1, _ = self.working_bbox
        page_h = getattr(self, "height", 0.0) or 0.0

        elements = Collection()
        elements.extend(self.blocks)
        elements.extend(self.shapes)
        if not elements:
            return

        lines = Collection()
        sections = []

        def close_section(num_col, elems, y_ref):
            if sections and sections[-1].num_cols == num_col == 1:
                column = sections[-1][0]
                column.union_bbox(elems)
                column.add_elements(elems)
            else:
                section = RawPage._create_section(num_col, elems, (X0, X1), y_ref)
                if section:
                    sections.append(section)

        pre_num_col = 1
        current_num_col = 1
        y_ref = Y0
        for row in elements.group_by_rows():
            cols = row.group_by_columns()
            current_num_col = len(cols)

            if current_num_col > 2:
                filtered = _two_primary_columns(cols, X0, X1)
                if filtered is not None:
                    cols = filtered
                    current_num_col = 2
                else:
                    current_num_col = 1

            if current_num_col == 2:
                u0, v0, u1, v1 = cols[0].bbox
                m0, n0, m1, n1 = cols[1].bbox
                x0 = (u1 + m0) / 2.0
                c1, c2 = x0 - X0, X1 - x0
                w1, w2 = u1 - u0, m1 - m0
                f = 2.0
                if c1 <= 0 or c2 <= 0 or not 1 / f <= c1 / c2 <= f or w1 / c1 < 0.33 or w2 / c2 < 0.33:
                    current_num_col = 1

            if pre_num_col == 2 and current_num_col == 1:
                # Keep tiny centered bottom page numbers outside the 2-column section
                is_bottom_pagenum = (
                    page_h > 0
                    and row.bbox[1] > page_h * 0.90
                    and (row.bbox[2] - row.bbox[0]) <= 40.0
                )
                if not is_bottom_pagenum:
                    l_cols = lines.group_by_columns()
                    if len(l_cols) > 2:
                        l_cols = _two_primary_columns(l_cols, X0, X1) or l_cols
                    pos = l_cols[0].bbox[2]
                    if row.bbox[2] <= pos or row.bbox[0] > pos:
                        current_num_col = 2
                    else:
                        x0, y0, x1, y1 = lines.bbox
                        if y1 - y0 < settings["min_section_height"]:
                            pre_num_col = 1

            elif pre_num_col == 2 and current_num_col == 2:
                combine = Collection(lines)
                combine.extend(row)
                comb_cols = combine.group_by_columns(sorted=False)
                if len(comb_cols) > 2:
                    comb_cols = _two_primary_columns(comb_cols, X0, X1) or comb_cols
                if len(comb_cols) == 1:
                    current_num_col = 1

            if current_num_col != pre_num_col:
                close_section(pre_num_col, lines, y_ref)
                if sections:
                    y_ref = sections[-1][-1].bbox[3]
                lines = Collection(row)
                pre_num_col = current_num_col
            else:
                lines.extend(row)

        close_section(current_num_col, lines, y_ref)
        return sections

    @staticmethod
    def patched_create_section(num_col: int, elements: Collection, h_range: tuple, y_ref: float):
        if not elements:
            return
        X0, X1 = h_range

        if num_col == 1:
            x0, y0, x1, y1 = elements.bbox
            column = Column().update_bbox((X0, y0, X1, y1))
            column.add_elements(elements)
            section = Section(space=0, columns=[column])
            before_space = y0 - y_ref
        else:
            cols = elements.group_by_columns()
            if len(cols) > 2:
                filtered = _two_primary_columns(cols, X0, X1)
                if filtered is not None:
                    cols = filtered
                else:
                    cols = sorted(
                        cols,
                        key=lambda c: (c.bbox[2] - c.bbox[0]) * (c.bbox[3] - c.bbox[1]),
                        reverse=True,
                    )[:2]
                    cols.sort(key=lambda c: c.bbox[0])
            u0, v0, u1, v1 = cols[0].bbox
            m0, n0, m1, n1 = cols[1].bbox
            u = (u1 + m0) / 2.0

            column_1 = Column().update_bbox((X0, v0, u, v1))
            column_1.add_elements(elements)

            column_2 = Column().update_bbox((u, n0, X1, n1))
            column_2.add_elements(elements)

            section = Section(space=0, columns=[column_1, column_2])
            before_space = min(v0, n0) - y_ref

        section.before_space = round(before_space, 1)
        return section

    def patched_section_make_docx(self, doc):
        section = doc.sections[-1]
        width_list = [c.bbox[2] - c.bbox[0] for c in self]
        space = self.space
        if len(width_list) >= 2:
            printable_pt = max(
                100.0,
                section.page_width.pt - section.left_margin.pt - section.right_margin.pt - 1.0,
            )
            total_needed = sum(width_list) + max(0, len(width_list) - 1) * space
            if total_needed > printable_pt:
                scale = (printable_pt - max(0, len(width_list) - 1) * space) / max(1.0, sum(width_list))
                width_list = [max(20.0, w * scale) for w in width_list]

        set_columns(section, width_list, space)

        # OOXML spec: trailing <w:col> should not carry w:space
        cols_el = section._sectPr.find(qn("w:cols"))
        if cols_el is not None:
            col_children = cols_el.findall(qn("w:col"))
            if col_children:
                col_children[-1].set(qn("w:space"), "0")

        for idx, column in enumerate(self):
            if idx > 0:
                # Genuine column break keeps both columns side-by-side in LibreOffice & Word
                body_children = list(doc.element.body)
                last_non_sect = None
                for ch in reversed(body_children):
                    if not ch.tag.endswith("sectPr"):
                        last_non_sect = ch
                        break
                if last_non_sect is not None and last_non_sect.tag.endswith("}p") and doc.paragraphs:
                    doc.paragraphs[-1].add_run().add_break(WD_BREAK.COLUMN)
                else:
                    brk_p = doc.add_paragraph()
                    brk_p.paragraph_format.space_before = Pt(0)
                    brk_p.paragraph_format.space_after = Pt(0)
                    brk_p.paragraph_format.line_spacing = Pt(1)
                    brk_p.add_run().add_break(WD_BREAK.COLUMN)

            column.make_docx(doc)

    def patched_extract_images(self, clip_image_res_ratio: float = 3.0):
        images = orig_extract_images(self, clip_image_res_ratio)
        existing = [pymupdf.Rect(im["bbox"]) for im in images if im.get("bbox")]
        cropbox = self._page.cropbox

        for info in self._page.get_image_info(xrefs=True):
            raw_bbox = info.get("bbox")
            if not raw_bbox:
                continue
            bbox = pymupdf.Rect(raw_bbox) & cropbox
            if bbox.is_empty or bbox.width < 8 or bbox.height < 8 or bbox.get_area() <= 16:
                continue
            if any(
                (bbox & ex).get_area() / max(1e-6, bbox.get_area()) > 0.5
                for ex in existing
            ):
                continue

            has_overlapping_text = bool(self._page.get_text("text", clip=bbox).strip())
            if not has_overlapping_text:
                clip_bbox = bbox * self._page.rotation_matrix if self._page.rotation else bbox
                clip_bbox = self._page.rect & clip_bbox
                if clip_bbox.is_empty:
                    continue
                pix = self._page.get_pixmap(
                    clip=clip_bbox,
                    matrix=pymupdf.Matrix(clip_image_res_ratio, clip_image_res_ratio),
                    alpha=False,
                )
                raw_dict = self._to_raw_dict(pix, bbox)
            else:
                raw_dict = self.clip_page_to_dict(
                    bbox, rm_image=False, clip_image_res_ratio=clip_image_res_ratio
                )

            images.append(raw_dict)
            existing.append(bbox)

        return images

    Spans.restore = patched_spans_restore
    RawPage.parse_section = patched_parse_section
    RawPage._create_section = patched_create_section
    Section.make_docx = patched_section_make_docx
    ImagesExtractor.extract_images = patched_extract_images
    try:
        yield
    finally:
        Spans.restore = orig_spans_restore
        RawPage.parse_section = orig_parse_section
        RawPage._create_section = orig_create_section
        Section.make_docx = orig_section_make_docx
        ImagesExtractor.extract_images = orig_extract_images


def _tighten_multicol_spacing(docx_path: Path) -> None:
    """Slightly tighten line spacing on 2-column documents so LibreOffice doesn't spill 1-2 lines per page."""
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(docx_path)
    has_multicol = False
    for sec in doc.sections:
        cols_el = sec._sectPr.find(qn("w:cols"))
        if cols_el is not None and (cols_el.get(qn("w:num")) or "1").isdigit() and int(cols_el.get(qn("w:num")) or "1") >= 2:
            has_multicol = True
            break
    if not has_multicol:
        return

    changed = False
    for para in doc.paragraphs:
        pf = para.paragraph_format
        if isinstance(pf.line_spacing, float) and pf.line_spacing > 1.0:
            new_ls = round(max(0.95, min(1.32, pf.line_spacing * 0.88)), 3)
            if new_ls != pf.line_spacing:
                pf.line_spacing = new_ls
                changed = True
    if changed:
        doc.save(docx_path)


def convert(pdf_path: Path, dest: Path) -> list[Path]:
    import tempfile
    import pymupdf
    from pdf2docx import Converter

    src_for_cv = pdf_path
    with tempfile.TemporaryDirectory(prefix="pdf2docx_", ignore_cleanup_errors=True) as td:
        doc = pymupdf.open(pdf_path)
        try:
            has_widgets_or_annots = any(page.first_widget or page.first_annot for page in doc)
            if has_widgets_or_annots:
                baked = Path(td) / f"{pdf_path.stem}_baked.pdf"
                doc.bake(annots=True, widgets=True)
                doc.save(str(baked))
                src_for_cv = baked
        finally:
            doc.close()

        with _patched_pdf2docx():
            cv = Converter(str(src_for_cv))
            try:
                cv.convert(str(dest), parse_stream_table=False)
            finally:
                cv.close()
    _tighten_multicol_spacing(dest)
    return [dest]
