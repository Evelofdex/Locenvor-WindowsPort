"""Create widescreen PowerPoint table slides from visible XLSX sheets via openpyxl + python-pptx."""

from __future__ import annotations

import math
from pathlib import Path

from converters.common import format_excel_value
from converters.xlsx_to_docx import _cell_fill_hex, _find_header_row_idx, _is_dark, _visible_sheet_bounds

_NAVY = (31, 78, 121)
_ACCENT = (46, 117, 182)
_DARK_TEXT = (33, 37, 41)
_MUTED = (108, 117, 125)
_LIGHT_BG = (245, 248, 252)

SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN_X = 0.45
CONTENT_W = SLIDE_W - 2 * MARGIN_X
CONTENT_TOP = 1.1
CONTENT_BOTTOM = 7.05
CONTENT_H = CONTENT_BOTTOM - CONTENT_TOP


def _rgb(hex_str: str | None):
    from pptx.dml.color import RGBColor

    if not hex_str or len(hex_str) != 6:
        return None
    try:
        return RGBColor(int(hex_str[0:2], 16), int(hex_str[2:4], 16), int(hex_str[4:6], 16))
    except ValueError:
        return None


def _add_chrome(prs, title: str, slide_num: int):
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(SLIDE_W), Inches(0.09))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(*_NAVY)
    bar.line.fill.background()

    tbox = slide.shapes.add_textbox(Inches(MARGIN_X), Inches(0.22), Inches(CONTENT_W), Inches(0.65))
    p = tbox.text_frame.paragraphs[0]
    p.text = title
    p.font.name = "Calibri"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = RGBColor(*_NAVY)

    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(MARGIN_X), Inches(0.92), Inches(CONTENT_W), Inches(0.02)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(*_ACCENT)
    line.line.fill.background()

    foot = slide.shapes.add_textbox(Inches(SLIDE_W - 0.9), Inches(7.1), Inches(0.55), Inches(0.28))
    fp = foot.text_frame.paragraphs[0]
    fp.text = str(slide_num)
    fp.font.name = "Calibri"
    fp.font.size = Pt(9.5)
    fp.font.color.rgb = RGBColor(*_MUTED)
    return slide


def convert(src: Path, dest: Path) -> list[Path]:
    import openpyxl
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt

    wb = openpyxl.load_workbook(src, data_only=True)
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    visible_sheets = [wb[name] for name in wb.sheetnames if wb[name].sheet_state == "visible"]
    if not visible_sheets:
        visible_sheets = [wb[wb.sheetnames[0]]]

    slide_num = 1
    for ws in visible_sheets:
        rows, cols = _visible_sheet_bounds(ws)
        if not rows or not cols:
            slide = _add_chrome(prs, f"{ws.title} (Empty)", slide_num)
            slide_num += 1
            continue

        n_rows, n_cols = len(rows), len(cols)
        col_map = {c: idx for idx, c in enumerate(cols)}

        # Format cell text matrix once
        texts = [["" for _ in range(n_cols)] for _ in range(n_rows)]
        for r_i, r in enumerate(rows):
            for c_i, c in enumerate(cols):
                cell = ws.cell(r, c)
                texts[r_i][c_i] = format_excel_value(cell.value, cell.number_format)

        # Proportional column widths across ALL visible columns (no truncation!)
        weights: list[float] = []
        for c_i, c in enumerate(cols):
            lens = [len(texts[r_i][c_i]) for r_i in range(n_rows) if texts[r_i][c_i]]
            max_len = max(lens, default=2)
            if max_len <= 3:
                w = 0.42 if n_cols >= 12 else 0.7
            else:
                w = min(4.2, max(0.75, math.sqrt(max_len) * 0.42))
            weights.append(w)
        total_w = sum(weights) or 1.0
        col_widths = [CONTENT_W * (w / total_w) for w in weights]

        # Header detection (repeat header row on continuation slides)
        hdr_idx = _find_header_row_idx(ws, rows, cols)
        # If there are title/banner rows before header, keep them on slide 1 only
        prefix_rows = list(range(0, hdr_idx)) if (hdr_idx is not None and hdr_idx > 0) else []
        header_row_indices = [hdr_idx] if hdr_idx is not None else []
        # Include second header row if row right below header is also dark-filled (e.g. Inventory)
        if hdr_idx is not None and hdr_idx + 1 < n_rows:
            next_r = rows[hdr_idx + 1]
            filled_next = sum(1 for c in cols if _cell_fill_hex(ws.cell(next_r, c)) is not None)
            if filled_next >= max(2, n_cols * 0.5) and _is_dark(_cell_fill_hex(ws.cell(next_r, cols[0]))):
                header_row_indices.append(hdr_idx + 1)

        data_start = (header_row_indices[-1] + 1) if header_row_indices else 0
        data_indices = list(range(data_start, n_rows))

        font_pt = 10.5 if n_cols <= 6 else 9.0 if n_cols <= 11 else 7.5
        max_rows_per_slide = 16 if font_pt >= 9.0 else 18
        if n_rows <= max_rows_per_slide + 3 and n_cols <= 10:
            chunks = [list(range(n_rows))]
        else:
            first_chunk_cap = max(4, max_rows_per_slide - len(prefix_rows) - len(header_row_indices))
            cont_chunk_cap = max(4, max_rows_per_slide - len(header_row_indices))

            chunks = []
            if not data_indices:
                chunks.append(prefix_rows + header_row_indices)
            else:
                cursor = 0
                first_slice = data_indices[cursor : cursor + first_chunk_cap]
                chunks.append(prefix_rows + header_row_indices + first_slice)
                cursor += len(first_slice)
                while cursor < len(data_indices):
                    sl = data_indices[cursor : cursor + cont_chunk_cap]
                    cursor += len(sl)
                    # Fold a tiny trailing 1-2 row orphan (e.g. TOTAL row) onto the previous slide
                    if len(sl) <= 2 and chunks and len(chunks[-1]) + len(sl) <= max_rows_per_slide + 2:
                        chunks[-1].extend(sl)
                    else:
                        chunks.append(header_row_indices + sl)

        for chunk_idx, row_indices in enumerate(chunks):
            if chunk_idx == 0:
                title = ws.title
            else:
                first_data_row = rows[row_indices[len(header_row_indices)]] if len(row_indices) > len(header_row_indices) else rows[row_indices[0]]
                last_data_row = rows[row_indices[-1]]
                title = f"{ws.title} (rows {first_data_row}–{last_data_row})"

            slide = _add_chrome(prs, title, slide_num)
            slide_num += 1

            r_count = len(row_indices)
            if len(chunks) == 1:
                row_h = max(0.24, min(0.42, (CONTENT_H - 0.15) / max(1, r_count + 1)))
            else:
                row_h = max(0.26, min(0.44, CONTENT_H / max(1, r_count)))
            tbl_h = min(CONTENT_H, r_count * row_h)

            tbl_shape = slide.shapes.add_table(
                r_count, n_cols, Inches(MARGIN_X), Inches(CONTENT_TOP), Inches(CONTENT_W), Inches(tbl_h)
            )
            tbl = tbl_shape.table
            for c_i, cw in enumerate(col_widths):
                tbl.columns[c_i].width = Inches(cw)

            chunk_row_map = {rows[orig_ri]: local_ri for local_ri, orig_ri in enumerate(row_indices)}

            for local_ri, orig_ri in enumerate(row_indices):
                tbl.rows[local_ri].height = Inches(row_h)
                r = rows[orig_ri]
                is_hdr = orig_ri in header_row_indices
                for c_i, c in enumerate(cols):
                    src_cell = ws.cell(r, c)
                    dst_cell = tbl.cell(local_ri, c_i)
                    dst_cell.text = texts[orig_ri][c_i]
                    dst_cell.margin_left = Inches(0.04)
                    dst_cell.margin_right = Inches(0.04)
                    dst_cell.margin_top = Inches(0.025)
                    dst_cell.margin_bottom = Inches(0.025)

                    fill_hex = _cell_fill_hex(src_cell)
                    dst_cell.fill.solid()
                    if fill_hex:
                        dst_cell.fill.fore_color.rgb = _rgb(fill_hex)
                        txt_color = RGBColor(255, 255, 255) if _is_dark(fill_hex) else RGBColor(*_DARK_TEXT)
                    elif is_hdr:
                        dst_cell.fill.fore_color.rgb = RGBColor(*_NAVY)
                        txt_color = RGBColor(255, 255, 255)
                    else:
                        dst_cell.fill.fore_color.rgb = (
                            RGBColor(*_LIGHT_BG) if local_ri % 2 == 0 else RGBColor(255, 255, 255)
                        )
                        txt_color = RGBColor(*_DARK_TEXT)

                    align = PP_ALIGN.LEFT
                    if isinstance(src_cell.value, (int, float)) and not isinstance(src_cell.value, bool):
                        align = PP_ALIGN.RIGHT
                    elif src_cell.alignment and src_cell.alignment.horizontal == "center":
                        align = PP_ALIGN.CENTER

                    is_bold = bool(src_cell.font and src_cell.font.bold) or is_hdr
                    for p in dst_cell.text_frame.paragraphs:
                        p.alignment = align
                        p.font.name = "Calibri"
                        p.font.size = Pt(font_pt)
                        p.font.bold = is_bold
                        p.font.color.rgb = txt_color

            # Apply merges that fall fully within this slide chunk
            for mrange in ws.merged_cells.ranges:
                if (
                    mrange.min_row in chunk_row_map
                    and mrange.max_row in chunk_row_map
                    and mrange.min_col in col_map
                    and mrange.max_col in col_map
                ):
                    r1, r2 = chunk_row_map[mrange.min_row], chunk_row_map[mrange.max_row]
                    c1, c2 = col_map[mrange.min_col], col_map[mrange.max_col]
                    if r2 > r1 or c2 > c1:
                        try:
                            tbl.cell(r1, c1).merge(tbl.cell(r2, c2))
                        except Exception:
                            pass

    prs.save(dest)
    return [dest]
