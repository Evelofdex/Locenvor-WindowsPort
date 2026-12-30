"""Extract slide titles, text, bullets, groups, charts, tables, images, and notes from PPTX into DOCX."""

from __future__ import annotations

import io
import math
from collections import Counter
from pathlib import Path


def _rgb_to_hex(rgb_color) -> str | None:
    try:
        if rgb_color is None:
            return None
        val = str(rgb_color).strip().upper()
        if len(val) == 6 and all(ch in "0123456789ABCDEF" for ch in val):
            return val
    except Exception:
        pass
    return None


def _shape_fill_hex(cell) -> str | None:
    try:
        fill = cell.fill
        if fill and fill.type is not None and str(fill.type).endswith("SOLID (1)"):
            hx = _rgb_to_hex(fill.fore_color.rgb)
            if hx and hx not in {"FFFFFF", "000000"}:
                return hx
    except Exception:
        pass
    return None


def _is_dark(hex_rgb: str | None) -> bool:
    if not hex_rgb or len(hex_rgb) != 6:
        return False
    try:
        r, g, b = int(hex_rgb[0:2], 16), int(hex_rgb[2:4], 16), int(hex_rgb[4:6], 16)
    except ValueError:
        return False
    return (0.299 * r + 0.587 * g + 0.114 * b) < 145


def iter_shapes_recursive(shapes, offset_left: int = 0, offset_top: int = 0):
    """Yield (shape, abs_left, abs_top) in visual reading order, recursing into GroupShapes."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    entries = []
    for sh in shapes:
        abs_left = offset_left + (sh.left or 0)
        abs_top = offset_top + (sh.top or 0)
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP and hasattr(sh, "shapes"):
            entries.extend(iter_shapes_recursive(sh.shapes, abs_left, abs_top))
        else:
            entries.append((sh, abs_left, abs_top))
    entries.sort(key=lambda item: (item[2], item[1]))
    return entries


def _shape_text(shape) -> str:
    if not getattr(shape, "has_text_frame", False):
        return ""
    return shape.text_frame.text.strip()


def _max_font_pt(shape) -> float:
    if not getattr(shape, "has_text_frame", False):
        return 0.0
    best = 0.0
    for p in shape.text_frame.paragraphs:
        if p.font and p.font.size:
            best = max(best, p.font.size.pt)
        for r in p.runs:
            if r.font and r.font.size:
                best = max(best, r.font.size.pt)
    return best


def collect_repeated_footers(prs) -> set[str]:
    """Find short text strings appearing near the bottom edge on >= 3 slides."""
    slide_h = prs.slide_height or 1
    counts: Counter[str] = Counter()
    for slide in prs.slides:
        seen_on_slide: set[str] = set()
        for sh, _, abs_top in iter_shapes_recursive(slide.shapes):
            if abs_top >= slide_h * 0.85:
                txt = _shape_text(sh)
                if txt and len(txt) <= 120:
                    seen_on_slide.add(txt)
        for txt in seen_on_slide:
            counts[txt] += 1
    return {txt for txt, cnt in counts.items() if cnt >= 3}


def is_footer_or_slidenum(shape, text: str, abs_top: int, slide_h: int, slide_idx: int, repeated_footers: set[str]) -> bool:
    from pptx.enum.shapes import PP_PLACEHOLDER

    if not text:
        return True
    try:
        if shape.is_placeholder and shape.placeholder_format.type in {
            PP_PLACEHOLDER.SLIDE_NUMBER,
            PP_PLACEHOLDER.FOOTER,
            PP_PLACEHOLDER.DATE,
        }:
            return True
    except Exception:
        pass
    if text in repeated_footers and abs_top >= slide_h * 0.82:
        return True
    if abs_top >= slide_h * 0.86 and text.strip().isdigit() and int(text.strip()) == slide_idx:
        return True
    return False


def pick_slide_title(slide, shape_entries, slide_idx: int, slide_h: int, repeated_footers: set[str]) -> tuple[str, object | None]:
    """Return (title_text, title_shape_to_skip)."""
    title_shape = getattr(slide.shapes, "title", None)
    if title_shape is not None:
        t = _shape_text(title_shape)
        if t:
            return t, title_shape

    best_shape = None
    best_score = -1.0
    best_text = ""
    for sh, _, abs_top in shape_entries:
        if not getattr(sh, "has_text_frame", False):
            continue
        txt = " ".join(line.strip() for line in _shape_text(sh).splitlines() if line.strip())
        if not txt or is_footer_or_slidenum(sh, txt, abs_top, slide_h, slide_idx, repeated_footers):
            continue
        fpt = _max_font_pt(sh)
        # Prefer larger font near top; allow section-divider mid-slide headings too
        if fpt >= 20 and len(txt) <= 95:
            score = fpt * 2.0 - (abs_top / max(1, slide_h)) * 10.0
            if score > best_score:
                best_score = score
                best_shape = sh
                best_text = txt
    if best_shape is not None:
        return best_text, best_shape
    return f"Slide {slide_idx}", None


def extract_chart_table(chart) -> tuple[str, list[list[str]]]:
    """Extract a native PPTX chart into (title, 2D rows)."""
    title = ""
    try:
        if chart.has_title and chart.chart_title.text_frame:
            title = chart.chart_title.text_frame.text.strip()
    except Exception:
        pass

    plot = chart.plots[0] if chart.plots else None
    if plot is None:
        return title, []

    categories: list[str] = []
    try:
        categories = [str(c.label) for c in plot.categories]
    except Exception:
        pass

    series_list = list(chart.series)
    if not series_list:
        return title, []

    header = ["Category"] + [str(s.name or f"Series {i}") for i, s in enumerate(series_list, start=1)]
    rows = [header]

    max_len = max([len(categories), *(len(list(s.values)) for s in series_list)], default=0)
    for idx in range(max_len):
        cat = categories[idx] if idx < len(categories) else f"Item {idx + 1}"
        row = [cat]
        for s in series_list:
            vals = list(s.values)
            v = vals[idx] if idx < len(vals) else None
            if v is None:
                row.append("")
            elif isinstance(v, float):
                row.append(f"{v:g}")
            else:
                row.append(str(v))
        rows.append(row)
    if not title:
        snames = [str(s.name).strip() for s in series_list if s.name]
        title = " vs ".join(snames) if snames else "Chart Data"
    return title, rows


def extract_pptx_table(tbl) -> tuple[list[list[str]], list[tuple[int, int, int, int]], dict[tuple[int, int], str]]:
    """Extract grid text, 0-based merges (r1,c1,r2,c2), and 0-based fill hex map."""
    n_rows = len(tbl.rows)
    n_cols = len(tbl.columns)
    grid = [["" for _ in range(n_cols)] for _ in range(n_rows)]
    merges: list[tuple[int, int, int, int]] = []
    fills: dict[tuple[int, int], str] = {}

    for r in range(n_rows):
        for c in range(n_cols):
            cell = tbl.cell(r, c)
            if cell.is_spanned:
                continue
            grid[r][c] = " ".join(line.strip() for line in cell.text.splitlines() if line.strip())
            fh = _shape_fill_hex(cell)
            if fh:
                fills[(r, c)] = fh
            if cell.is_merge_origin:
                r2 = r + max(1, cell.span_height) - 1
                c2 = c + max(1, cell.span_width) - 1
                if r2 > r or c2 > c:
                    merges.append((r, c, r2, c2))
                    if fh:
                        for rr in range(r, r2 + 1):
                            for cc in range(c, c2 + 1):
                                fills.setdefault((rr, cc), fh)
    return grid, merges, fills


def _set_cell_shading(cell, hex_rgb: str) -> None:
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}shd"):
        tcPr.remove(old)
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{hex_rgb}"/>'))


def _render_word_table(doc, grid: list[list[str]], merges=None, fills=None, *, header_rows: int = 1) -> None:
    from docx.oxml import OxmlElement
    from docx.shared import Pt, RGBColor

    if not grid:
        return
    n_rows = len(grid)
    n_cols = max(len(r) for r in grid)
    if n_cols == 0:
        return
    w_tbl = doc.add_table(rows=n_rows, cols=n_cols)
    w_tbl.style = "Table Grid"
    fills = fills or {}
    for r in range(n_rows):
        trPr = w_tbl.rows[r]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if r < header_rows:
            trPr.append(OxmlElement("w:tblHeader"))
        for c in range(n_cols):
            val = grid[r][c] if c < len(grid[r]) else ""
            dst = w_tbl.cell(r, c)
            p = dst.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            if r < header_rows and n_rows > header_rows:
                p.paragraph_format.keep_with_next = True
            run = p.add_run(val)
            run.font.name = "Calibri"
            run.font.size = Pt(9.5)

            fh = fills.get((r, c))
            if fh:
                _set_cell_shading(dst, fh)
                if _is_dark(fh):
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                if r < header_rows:
                    run.font.bold = True
            elif r < header_rows:
                _set_cell_shading(dst, "1F4E79")
                run.font.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for r1, c1, r2, c2 in (merges or []):
        try:
            w_tbl.cell(r1, c1).merge(w_tbl.cell(r2, c2))
        except Exception:
            pass


def convert(src: Path, dest: Path) -> list[Path]:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    prs = Presentation(src)
    doc = Document()
    slide_h = prs.slide_height or 1
    repeated_footers = collect_repeated_footers(prs)

    for idx, slide in enumerate(prs.slides, start=1):
        entries = iter_shapes_recursive(slide.shapes)
        title_text, title_shape = pick_slide_title(slide, entries, idx, slide_h, repeated_footers)

        h = doc.add_heading(title_text, level=1)
        for run in h.runs:
            run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

        seen_group_texts: list[str] = []
        title_shape_id = title_shape.shape_id if title_shape is not None else None
        for sh, _, abs_top in entries:
            if title_shape_id is not None and sh.shape_id == title_shape_id:
                continue

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    blob = sh.image.blob
                    if blob:
                        iw = sh.width.inches if sh.width else 4.0
                        target_w = min(5.8, max(1.6, iw * 0.65))
                        p_img = doc.add_paragraph()
                        p_img.add_run().add_picture(io.BytesIO(blob), width=Inches(target_w))
                except Exception:
                    pass
                continue

            if sh.has_table:
                grid, merges, fills = extract_pptx_table(sh.table)
                hdr_rows = 2 if (len(grid) >= 2 and merges and any(r1 == 0 and r2 == 0 and c2 > c1 for r1, c1, r2, c2 in merges)) else 1
                _render_word_table(doc, grid, merges, fills, header_rows=hdr_rows)
                doc.add_paragraph()
                continue

            if sh.has_chart:
                c_title, c_rows = extract_chart_table(sh.chart)
                if c_rows:
                    cp = doc.add_paragraph()
                    cp.paragraph_format.keep_with_next = True
                    cr = cp.add_run(f"Chart: {c_title}")
                    cr.font.bold = True
                    cr.font.size = Pt(10.5)
                    cr.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
                    _render_word_table(doc, c_rows, header_rows=1)
                    doc.add_paragraph()
                continue

            if sh.has_text_frame:
                raw_txt = _shape_text(sh)
                if is_footer_or_slidenum(sh, raw_txt, abs_top, slide_h, idx, repeated_footers):
                    continue
                paras = [p for p in sh.text_frame.paragraphs if p.text.strip()]
                if not paras:
                    continue
                # Join wrapped lines inside tiny flowchart/badge boxes into a single clean line
                box_w_in = (sh.width / 914400.0) if sh.width else 4.0
                if len(paras) > 1 and box_w_in <= 3.0 and all((p.level or 0) == 0 for p in paras):
                    joined = " ".join(p.text.strip() for p in paras)
                    if joined not in seen_group_texts:
                        seen_group_texts.append(joined)
                        p = doc.add_paragraph(joined)
                        p.paragraph_format.space_after = Pt(3)
                    continue

                is_list_box = any((p.level or 0) > 0 for p in paras) or (
                    len(paras) >= 3 and sh.is_placeholder
                )
                for p_src in paras:
                    txt = p_src.text.strip()
                    lvl = p_src.level or 0
                    if is_list_box or lvl > 0:
                        p = doc.add_paragraph()
                        bullet = "• " if lvl == 0 else "– " if lvl == 1 else "▪ "
                        p.paragraph_format.left_indent = Inches(0.25 * (lvl + 1))
                        p.paragraph_format.space_after = Pt(2)
                        run = p.add_run(f"{bullet}{txt}")
                        run.font.size = Pt(10.5)
                    else:
                        p = doc.add_paragraph()
                        p.paragraph_format.space_after = Pt(3)
                        for r_src in p_src.runs or []:
                            if not r_src.text:
                                continue
                            rr = p.add_run(r_src.text)
                            rr.font.bold = bool(r_src.font.bold) if r_src.font else False
                            rr.font.italic = bool(r_src.font.italic) if r_src.font else False
                            rr.font.size = Pt(10.5)
                        if not p.runs:
                            run = p.add_run(txt)
                            run.font.size = Pt(10.5)

        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                np = doc.add_paragraph()
                np.paragraph_format.left_indent = Inches(0.3)
                np.paragraph_format.space_before = Pt(4)
                lbl = np.add_run("Speaker Notes: ")
                lbl.font.bold = True
                lbl.font.italic = True
                lbl.font.size = Pt(9.5)
                lbl.font.color.rgb = RGBColor(0x5A, 0x6A, 0x7A)
                body = np.add_run(" ".join(notes.split()))
                body.font.italic = True
                body.font.size = Pt(9.5)
                body.font.color.rgb = RGBColor(0x5A, 0x6A, 0x7A)

    doc.save(dest)
    return [dest]
