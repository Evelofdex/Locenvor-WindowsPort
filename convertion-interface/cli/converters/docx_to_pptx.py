"""Generate widescreen 16:9 PPTX slides from DOCX in document order (text, tables, callouts, images)."""

from __future__ import annotations

import io
import math
from pathlib import Path

from converters.docx_to_xlsx import _parse_docx_table

_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

_NAVY = (31, 78, 121)
_ACCENT = (46, 117, 182)
_DARK_TEXT = (33, 37, 41)
_MUTED = (108, 117, 125)
_LIGHT_BG = (245, 248, 252)
_BORDER_GRAY = (210, 218, 226)

SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN_X = 0.65
CONTENT_W = SLIDE_W - 2 * MARGIN_X
CONTENT_TOP = 1.25
CONTENT_BOTTOM = 6.9
CONTENT_H = CONTENT_BOTTOM - CONTENT_TOP


def _hex_to_rgb(hex_str: str | None):
    from pptx.dml.color import RGBColor

    if not hex_str or len(hex_str) != 6:
        return None
    try:
        return RGBColor(int(hex_str[0:2], 16), int(hex_str[2:4], 16), int(hex_str[4:6], 16))
    except ValueError:
        return None


def _is_dark(hex_str: str | None) -> bool:
    if not hex_str or len(hex_str) != 6:
        return False
    try:
        r, g, b = int(hex_str[0:2], 16), int(hex_str[2:4], 16), int(hex_str[4:6], 16)
    except ValueError:
        return False
    return (0.299 * r + 0.587 * g + 0.114 * b) < 145


def _para_meta(p_elem) -> tuple[str, str, int]:
    """Return (text, style_lower, bullet_level_or_minus1)."""
    parts: list[str] = []
    for node in p_elem.iter():
        if node.tag == f"{_W_NS}t" and node.text:
            parts.append(node.text)
        elif node.tag == f"{_W_NS}br":
            parts.append("\n")
    text = "".join(parts).strip()
    pPr = p_elem.find(f"{_W_NS}pPr")
    style = ""
    level = -1
    if pPr is not None:
        ps = pPr.find(f"{_W_NS}pStyle")
        if ps is not None:
            style = (ps.get(f"{_W_NS}val") or "").lower()
        numPr = pPr.find(f"{_W_NS}numPr")
        if numPr is not None:
            ilvl = numPr.find(f"{_W_NS}ilvl")
            if ilvl is not None and ilvl.get(f"{_W_NS}val"):
                try:
                    level = int(ilvl.get(f"{_W_NS}val"))
                except ValueError:
                    level = 0
            else:
                level = 0
    return text, style, level


def _para_images(doc, p_elem) -> list[bytes]:
    blobs: list[bytes] = []
    for blip in p_elem.iter(f"{_A_NS}blip"):
        r_id = blip.get(f"{_R_NS}embed")
        if r_id and r_id in doc.part.related_parts:
            part = doc.part.related_parts[r_id]
            if hasattr(part, "blob"):
                blobs.append(part.blob)
    return blobs


def _add_slide_chrome(prs, title: str, slide_num: int):
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Top accent bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(SLIDE_W), Inches(0.1))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(*_NAVY)
    bar.line.fill.background()

    # Title box
    title_box = slide.shapes.add_textbox(Inches(MARGIN_X), Inches(0.28), Inches(CONTENT_W), Inches(0.72))
    tf = title_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = "Calibri"
    p.font.size = Pt(24 if len(title) <= 55 else 20 if len(title) <= 80 else 17)
    p.font.bold = True
    p.font.color.rgb = RGBColor(*_NAVY)

    # Subtle divider line
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(MARGIN_X), Inches(1.03), Inches(CONTENT_W), Inches(0.02)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(*_ACCENT)
    line.line.fill.background()

    # Footer slide number
    foot = slide.shapes.add_textbox(Inches(SLIDE_W - 1.2), Inches(7.05), Inches(0.6), Inches(0.3))
    fp = foot.text_frame.paragraphs[0]
    fp.text = str(slide_num)
    fp.font.name = "Calibri"
    fp.font.size = Pt(10)
    fp.font.color.rgb = RGBColor(*_MUTED)

    return slide


def _add_title_slide(prs, title: str, subtitles: list[str], meta_rows: list[tuple[str, str]]):
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(SLIDE_W), Inches(SLIDE_H))
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(*_NAVY)
    bg.line.fill.background()

    # Left accent stripe
    stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.28), Inches(SLIDE_H))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = RGBColor(*_ACCENT)
    stripe.line.fill.background()

    tbox = slide.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.3), Inches(1.5))
    tf = tbox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = "Calibri"
    p.font.size = Pt(42 if len(title) <= 36 else 32)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    if subtitles:
        sbox = slide.shapes.add_textbox(Inches(1.0), Inches(3.25), Inches(11.0), Inches(1.3))
        stf = sbox.text_frame
        stf.word_wrap = True
        for idx, sub in enumerate(subtitles[:3]):
            sp = stf.paragraphs[0] if idx == 0 else stf.add_paragraph()
            sp.text = sub
            sp.font.name = "Calibri"
            sp.font.size = Pt(20)
            sp.font.italic = True
            sp.font.color.rgb = RGBColor(218, 232, 245)
            sp.space_after = Pt(6)

    if meta_rows:
        mbox = slide.shapes.add_textbox(Inches(1.0), Inches(4.85), Inches(10.8), Inches(2.0))
        mtf = mbox.text_frame
        mtf.word_wrap = True
        for idx, (k, v) in enumerate(meta_rows[:6]):
            mp = mtf.paragraphs[0] if idx == 0 else mtf.add_paragraph()
            mp.text = f"{k}: {v}" if k else v
            mp.font.name = "Calibri"
            mp.font.size = Pt(13)
            mp.font.color.rgb = RGBColor(200, 220, 238)
            mp.space_after = Pt(3)


def _estimate_para_height(text: str, font_pt: float, box_w_in: float, level: int = 0) -> float:
    indent_in = max(0, level) * 0.35
    usable_in = max(2.0, box_w_in - indent_in - 0.3)
    chars_per_line = max(24, int(usable_in * 72.0 / (font_pt * 0.52)))
    lines = sum(max(1, math.ceil(len(part) / chars_per_line)) for part in (text.splitlines() or [""]))
    return (lines * font_pt * 1.2 + 5.0) / 72.0


def _render_text_slide(prs, title: str, items: list[tuple[str, str, int]], slide_num: int):
    """items: list of (kind, text, level) where kind in {'para', 'bullet', 'callout'}."""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    slide = _add_slide_chrome(prs, title, slide_num)
    y = CONTENT_TOP

    i = 0
    while i < len(items):
        kind, text, level = items[i]
        if kind == "callout":
            h = max(0.7, min(2.2, _estimate_para_height(text, 13, CONTENT_W - 0.4) + 0.25))
            box = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(MARGIN_X),
                Inches(y),
                Inches(CONTENT_W),
                Inches(h),
            )
            box.adjustments[0] = 0.06
            is_warn = "warning" in text.lower() or "⚠" in text
            box.fill.solid()
            box.fill.fore_color.rgb = RGBColor(253, 237, 232) if is_warn else RGBColor(232, 241, 250)
            box.line.color.rgb = RGBColor(192, 57, 43) if is_warn else RGBColor(*_ACCENT)
            box.line.width = Pt(1.25)
            tf = box.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.2)
            tf.margin_right = Inches(0.2)
            tf.margin_top = Inches(0.1)
            tf.margin_bottom = Inches(0.1)
            p = tf.paragraphs[0]
            p.text = text
            p.font.name = "Calibri"
            p.font.size = Pt(13)
            p.font.color.rgb = RGBColor(*_DARK_TEXT)
            y += h + 0.16
            i += 1
            continue

        # Batch consecutive para/bullet items into one textbox
        batch: list[tuple[str, str, int]] = []
        while i < len(items) and items[i][0] != "callout":
            batch.append(items[i])
            i += 1

        font_pt = 15 if sum(len(t) for _, t, _ in batch) < 420 else 13.5
        batch_h = sum(_estimate_para_height(t, font_pt, CONTENT_W, lv) for _, t, lv in batch)
        batch_h = max(0.5, min(CONTENT_BOTTOM - y, batch_h + 0.15))

        tbox = slide.shapes.add_textbox(Inches(MARGIN_X), Inches(y), Inches(CONTENT_W), Inches(batch_h))
        tf = tbox.text_frame
        tf.word_wrap = True
        for b_idx, (bk, bt, blv) in enumerate(batch):
            p = tf.paragraphs[0] if b_idx == 0 else tf.add_paragraph()
            prefix = ""
            if bk == "bullet":
                bullet_char = "• " if blv <= 0 else "– " if blv == 1 else "▪ "
                prefix = ("    " * min(3, max(0, blv))) + bullet_char
            p.text = f"{prefix}{bt}"
            p.font.name = "Calibri"
            p.font.size = Pt(font_pt)
            p.font.color.rgb = RGBColor(*_DARK_TEXT)
            p.space_after = Pt(6 if bk == "para" else 4)
        y += batch_h + 0.1


def _chunk_text_items(items: list[tuple[str, str, int]]) -> list[list[tuple[str, str, int]]]:
    chunks: list[list[tuple[str, str, int]]] = []
    current: list[tuple[str, str, int]] = []
    used_h = 0.0
    max_h = CONTENT_H - 0.15

    for item in items:
        kind, text, level = item
        if kind == "callout":
            est = max(0.75, min(2.2, _estimate_para_height(text, 13, CONTENT_W - 0.4) + 0.25)) + 0.16
        else:
            est = _estimate_para_height(text, 14.5, CONTENT_W, level)
        if current and used_h + est > max_h:
            chunks.append(current)
            current = []
            used_h = 0.0
        current.append(item)
        used_h += est

    if current:
        chunks.append(current)
    return chunks


def _render_table_slides(
    prs,
    title: str,
    grid: list[list[str]],
    merges: list[tuple[int, int, int, int]],
    fills: dict[tuple[int, int], str],
    slide_num_start: int,
    *,
    banner: str | None = None,
) -> int:
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    if not grid:
        return slide_num_start

    n_rows = len(grid)
    n_cols = max(len(r) for r in grid)
    if n_cols == 0:
        return slide_num_start

    font_pt = 11.0 if n_cols <= 4 else 10.0 if n_cols <= 6 else 8.5 if n_cols <= 9 else 7.5
    max_data_rows = 12 if font_pt >= 10 else 15
    header_row = grid[0] if n_rows > 1 else None
    data_rows = grid[1:] if n_rows > 1 else grid

    # Proportional column widths based on max text length per column
    col_weights: list[float] = []
    for c in range(n_cols):
        lens = [len(str(row[c])) for row in grid if c < len(row) and row[c]]
        w = max(8.0, min(42.0, max(lens, default=8)))
        col_weights.append(math.sqrt(w))
    total_weight = sum(col_weights) or 1.0
    col_widths = [CONTENT_W * (w / total_weight) for w in col_weights]

    # Split data rows across slides if tall
    slide_num = slide_num_start
    chunks = [data_rows[i : i + max_data_rows] for i in range(0, len(data_rows), max_data_rows)] or [[]]

    for chunk_idx, chunk in enumerate(chunks):
        slide_title = title if chunk_idx == 0 else f"{title} (cont.)"
        slide = _add_slide_chrome(prs, slide_title, slide_num)
        slide_num += 1

        y_top = CONTENT_TOP
        if banner and chunk_idx == 0:
            bbox = slide.shapes.add_textbox(Inches(MARGIN_X), Inches(y_top), Inches(CONTENT_W), Inches(0.45))
            btf = bbox.text_frame
            btf.word_wrap = True
            bp = btf.paragraphs[0]
            bp.text = banner
            bp.font.name = "Calibri"
            bp.font.size = Pt(12)
            bp.font.italic = True
            bp.font.color.rgb = RGBColor(*_MUTED)
            y_top += 0.48

        rows_to_draw = ([header_row] + chunk) if header_row is not None else chunk
        total_r = len(rows_to_draw)
        est_row_h = max(0.34, min(0.62, (CONTENT_BOTTOM - y_top) / max(1, total_r)))
        tbl_h = min(CONTENT_BOTTOM - y_top, total_r * est_row_h)

        shape = slide.shapes.add_table(
            total_r, n_cols, Inches(MARGIN_X), Inches(y_top), Inches(CONTENT_W), Inches(tbl_h)
        )
        tbl = shape.table

        for c_idx, cw in enumerate(col_widths):
            tbl.columns[c_idx].width = Inches(cw)

        for r_idx, row in enumerate(rows_to_draw):
            tbl.rows[r_idx].height = Inches(est_row_h)
            is_hdr = header_row is not None and r_idx == 0
            orig_r_1 = 1 if is_hdr else (1 + chunk_idx * max_data_rows + r_idx + (0 if header_row is not None else -0))
            if header_row is None:
                orig_r_1 = chunk_idx * max_data_rows + r_idx + 1
            for c_idx in range(n_cols):
                val = row[c_idx] if c_idx < len(row) else ""
                cell = tbl.cell(r_idx, c_idx)
                cell.text = val
                cell.margin_left = Inches(0.06)
                cell.margin_right = Inches(0.06)
                cell.margin_top = Inches(0.04)
                cell.margin_bottom = Inches(0.04)

                fill_hex = fills.get((orig_r_1, c_idx + 1))
                cell.fill.solid()
                if is_hdr:
                    rgb = _hex_to_rgb(fill_hex) if fill_hex else RGBColor(*_NAVY)
                    cell.fill.fore_color.rgb = rgb
                    txt_color = RGBColor(255, 255, 255) if (not fill_hex or _is_dark(fill_hex)) else RGBColor(*_DARK_TEXT)
                elif fill_hex:
                    cell.fill.fore_color.rgb = _hex_to_rgb(fill_hex)
                    txt_color = RGBColor(255, 255, 255) if _is_dark(fill_hex) else RGBColor(*_DARK_TEXT)
                else:
                    cell.fill.fore_color.rgb = RGBColor(*_LIGHT_BG) if r_idx % 2 == 0 else RGBColor(255, 255, 255)
                    txt_color = RGBColor(*_DARK_TEXT)

                for p in cell.text_frame.paragraphs:
                    p.font.name = "Calibri"
                    p.font.size = Pt(font_pt)
                    p.font.bold = is_hdr
                    p.font.color.rgb = txt_color

        # Apply merges only for single-chunk tables so row indices always stay exact
        if len(chunks) == 1:
            for r1, c1, r2, c2 in merges:
                if r2 <= total_r and c2 <= n_cols:
                    try:
                        tbl.cell(r1 - 1, c1 - 1).merge(tbl.cell(r2 - 1, c2 - 1))
                    except Exception:
                        pass

    return slide_num


def _render_image_slide(prs, title: str, blob: bytes, caption: str | None, slide_num: int):
    from PIL import Image
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    slide = _add_slide_chrome(prs, title, slide_num)
    with Image.open(io.BytesIO(blob)) as img:
        iw, ih = img.size

    max_h = CONTENT_H - (0.5 if caption else 0.1)
    max_w = CONTENT_W
    scale = min(max_w / max(1, iw), max_h / max(1, ih))
    pic_w = iw * scale
    pic_h = ih * scale
    left = MARGIN_X + (max_w - pic_w) / 2.0
    top = CONTENT_TOP + (max_h - pic_h) / 2.0
    slide.shapes.add_picture(io.BytesIO(blob), Inches(left), Inches(top), width=Inches(pic_w), height=Inches(pic_h))

    if caption:
        cbox = slide.shapes.add_textbox(
            Inches(MARGIN_X), Inches(top + pic_h + 0.12), Inches(CONTENT_W), Inches(0.4)
        )
        cp = cbox.text_frame.paragraphs[0]
        cp.text = caption
        cp.font.name = "Calibri"
        cp.font.size = Pt(12)
        cp.font.italic = True
        cp.font.color.rgb = RGBColor(*_MUTED)


def convert(src: Path, dest: Path) -> list[Path]:
    from docx import Document
    from pptx import Presentation
    from pptx.util import Inches

    doc = Document(src)
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    body_children = list(doc.element.body)

    # Identify cover block before first Heading 1 / Table of Contents
    cover_title = src.stem
    cover_subtitles: list[str] = []
    cover_meta: list[tuple[str, str]] = []
    start_idx = 0
    saw_cover_heading = False

    for idx, child in enumerate(body_children):
        if child.tag == f"{_W_NS}p":
            txt, style, _ = _para_meta(child)
            if not txt:
                continue
            low = txt.lower()
            if style.startswith("heading") or "table of contents" in low:
                start_idx = idx
                break
            if not saw_cover_heading:
                cover_title = txt
                saw_cover_heading = True
            else:
                cover_subtitles.append(txt)
        elif child.tag == f"{_W_NS}tbl":
            if saw_cover_heading and not cover_meta:
                grid, _, _, _ = _parse_docx_table(child)
                if grid and max(len(r) for r in grid) == 2 and len(grid) <= 8:
                    for row in grid:
                        cover_meta.append((row[0], row[1] if len(row) > 1 else ""))
                    start_idx = idx + 1
                    break
            start_idx = idx
            break
    else:
        start_idx = len(body_children)

    _add_title_slide(prs, cover_title, cover_subtitles, cover_meta)
    slide_num = 2

    current_title = cover_title
    pending_items: list[tuple[str, str, int]] = []
    pending_images: list[bytes] = []

    def flush_text() -> None:
        nonlocal slide_num
        if not pending_items:
            return
        chunks = _chunk_text_items(pending_items)
        for c_idx, chunk in enumerate(chunks):
            stitle = current_title if c_idx == 0 else f"{current_title} (cont.)"
            _render_text_slide(prs, stitle, chunk, slide_num)
            slide_num += 1
        pending_items.clear()

    def flush_images(caption: str | None = None) -> None:
        nonlocal slide_num
        for blob in pending_images:
            _render_image_slide(prs, current_title, blob, caption, slide_num)
            slide_num += 1
        pending_images.clear()

    for child in body_children[start_idx:]:
        if child.tag == f"{_W_NS}p":
            txt, style, level = _para_meta(child)
            imgs = _para_images(doc, child)
            if imgs:
                flush_text()
                pending_images.extend(imgs)
            if not txt:
                continue
            if style.startswith("heading"):
                flush_images()
                flush_text()
                current_title = txt
                continue
            if pending_images and ("figure" in txt.lower() or "fig." in txt.lower()):
                flush_images(caption=txt)
                continue
            if pending_images:
                flush_images()
            kind = "bullet" if level >= 0 else "para"
            pending_items.append((kind, txt, max(0, level)))

        elif child.tag == f"{_W_NS}tbl":
            if pending_images:
                flush_images()
            grid, merges, fills, nested = _parse_docx_table(child)
            if not grid:
                continue

            # 1x1 callout box stays inline with surrounding text
            if len(grid) == 1 and len(grid[0]) == 1 and not nested:
                val = (grid[0][0] or "").strip()
                if val:
                    pending_items.append(("callout", val, 0))
                continue

            flush_text()
            if len(grid) == 1 and nested:
                banner = " — ".join(t.strip() for t in grid[0] if t and t.strip()) or None
                for _, n_tbl in nested:
                    n_grid, n_merges, n_fills, _ = _parse_docx_table(n_tbl)
                    slide_num = _render_table_slides(
                        prs, current_title, n_grid, n_merges, n_fills, slide_num, banner=banner
                    )
            else:
                slide_num = _render_table_slides(prs, current_title, grid, merges, fills, slide_num)

    if pending_images:
        flush_images()
    flush_text()

    prs.save(dest)
    return [dest]
