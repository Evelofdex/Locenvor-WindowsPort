"""Build formatted Word tables from visible XLSX sheets via openpyxl + python-docx."""

from __future__ import annotations

import io
import math
from pathlib import Path

from converters.common import format_excel_value


def _rgb_from_openpyxl_color(color) -> str | None:
    if color is None:
        return None
    if color.type == "rgb" and color.rgb:
        rgb = str(color.rgb).upper()
        if len(rgb) == 8:
            rgb = rgb[2:]
        if len(rgb) == 6 and rgb not in {"000000", "FFFFFF"}:
            return rgb
    return None


def _cell_fill_hex(cell) -> str | None:
    fill = cell.fill
    if not fill or not fill.fill_type or fill.fill_type == "none":
        return None
    return _rgb_from_openpyxl_color(fill.fgColor)


def _is_dark(hex_rgb: str | None) -> bool:
    if not hex_rgb or len(hex_rgb) != 6:
        return False
    try:
        r, g, b = int(hex_rgb[0:2], 16), int(hex_rgb[2:4], 16), int(hex_rgb[4:6], 16)
    except ValueError:
        return False
    return (0.299 * r + 0.587 * g + 0.114 * b) < 145


def _visible_sheet_bounds(ws) -> tuple[list[int], list[int]]:
    """Return sorted visible row indices and column indices (1-based) containing data/fills/merges."""
    from openpyxl.utils import get_column_letter

    hidden_cols = {
        col_letter.upper()
        for col_letter, dim in ws.column_dimensions.items()
        if dim.hidden
    }
    hidden_rows = {
        row_idx
        for row_idx, dim in ws.row_dimensions.items()
        if dim.hidden
    }

    min_r = min_c = 10**9
    max_r = max_c = 0

    for row in ws.iter_rows():
        for cell in row:
            r, c = cell.row, cell.column
            if r in hidden_rows or get_column_letter(c).upper() in hidden_cols:
                continue
            has_val = cell.value is not None and str(cell.value).strip() != ""
            has_fill = _cell_fill_hex(cell) is not None
            if has_val or has_fill:
                min_r = min(min_r, r)
                max_r = max(max_r, r)
                min_c = min(min_c, c)
                max_c = max(max_c, c)

    if max_r == 0 or max_c == 0:
        return [], []

    # Check if any rows are completely empty inside bounds only keep rows between min_r..max_r
    rows = [r for r in range(min_r, max_r + 1) if r not in hidden_rows]
    cols = [
        c
        for c in range(min_c, max_c + 1)
        if get_column_letter(c).upper() not in hidden_cols
    ]
    return rows, cols


def _set_cell_shading(cell, hex_rgb: str) -> None:
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}shd"):
        tcPr.remove(old)
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{hex_rgb}"/>'))


def _set_cell_margins(cell, top: int = 45, bottom: int = 45, left: int = 70, right: int = 70) -> None:
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tcMar"):
        tcPr.remove(old)
    tcPr.append(
        parse_xml(
            f'<w:tcMar {nsdecls("w")}>'
            f'<w:top w:w="{top}" w:type="dxa"/>'
            f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
            f'<w:left w:w="{left}" w:type="dxa"/>'
            f'<w:right w:w="{right}" w:type="dxa"/>'
            f"</w:tcMar>"
        )
    )


def _set_row_flags(row, *, is_header: bool = False, cant_split: bool = True) -> None:
    from docx.oxml import OxmlElement

    trPr = row._tr.get_or_add_trPr()
    if is_header:
        trPr.append(OxmlElement("w:tblHeader"))
    if cant_split:
        trPr.append(OxmlElement("w:cantSplit"))


def _set_table_col_widths(table, col_widths_in: list[float]) -> None:
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    from docx.shared import Inches

    tblPr = table._tbl.tblPr
    total_dxa = sum(int(round(w * 1440)) for w in col_widths_in)
    for tag in ("tblW", "tblLayout"):
        for old in tblPr.findall(f"{{http://schemas.openxmlformats.org/wordprocessingml/2006/main}}{tag}"):
            tblPr.remove(old)
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))

    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        for child in list(tblGrid):
            tblGrid.remove(child)
        for w in col_widths_in:
            dxa = max(220, int(round(w * 1440)))
            tblGrid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{dxa}"/>'))

    for row in table.rows:
        for c_idx, w in enumerate(col_widths_in):
            if c_idx < len(row.cells):
                row.cells[c_idx].width = Inches(w)


def _configure_section(section, landscape: bool) -> float:
    from docx.enum.section import WD_ORIENT
    from docx.shared import Inches

    if landscape:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Inches(11.0)
        section.page_height = Inches(8.5)
        margin = 0.45
    else:
        section.orientation = WD_ORIENT.PORTRAIT
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        margin = 0.65
    section.left_margin = Inches(margin)
    section.right_margin = Inches(margin)
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.55)
    return float(section.page_width.inches) - 2.0 * margin


def _find_header_row_idx(ws, rows: list[int], cols: list[int]) -> int | None:
    """Detect the primary header row index (0-based into `rows`) via fill or bold cells."""
    for i, r in enumerate(rows[:5]):
        filled = sum(1 for c in cols if _cell_fill_hex(ws.cell(r, c)) is not None)
        if filled >= max(2, len(cols) * 0.5):
            return i
    if rows:
        return 0
    return None


def convert(src: Path, dest: Path) -> list[Path]:
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt, RGBColor
    import openpyxl

    wb = openpyxl.load_workbook(src, data_only=True)
    doc = Document()

    visible_sheets = [wb[name] for name in wb.sheetnames if wb[name].sheet_state == "visible"]
    if not visible_sheets:
        visible_sheets = [wb[wb.sheetnames[0]]]

    first_section = True
    for ws in visible_sheets:
        rows, cols = _visible_sheet_bounds(ws)
        landscape = len(cols) > 6
        if first_section:
            usable_w = _configure_section(doc.sections[0], landscape=landscape)
            first_section = False
        else:
            new_sec = doc.add_section(WD_SECTION.NEW_PAGE)
            usable_w = _configure_section(new_sec, landscape=landscape)

        h = doc.add_heading(ws.title, level=1)
        for run in h.runs:
            run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

        # Embed sheet images (e.g. company logo on Dashboard) cleanly above table
        for img in getattr(ws, "_images", []):
            try:
                raw = img._data()
                if raw:
                    p_img = doc.add_paragraph()
                    w_in = min(usable_w * 0.45, max(1.0, (img.width or 160) / 96.0))
                    p_img.add_run().add_picture(io.BytesIO(raw), width=Inches(w_in))
            except Exception:
                pass

        if not rows or not cols:
            doc.add_paragraph("(Empty sheet)")
            continue

        row_map = {r: idx for idx, r in enumerate(rows)}
        col_map = {c: idx for idx, c in enumerate(cols)}
        n_rows, n_cols = len(rows), len(cols)

        # Determine text matrix and proportional column widths
        texts = [["" for _ in range(n_cols)] for _ in range(n_rows)]
        for r_i, r in enumerate(rows):
            for c_i, c in enumerate(cols):
                cell = ws.cell(r, c)
                texts[r_i][c_i] = format_excel_value(cell.value, cell.number_format)

        # Compute column widths respecting Excel widths / content length
        weights: list[float] = []
        for c_i, c in enumerate(cols):
            lens = [len(texts[r_i][c_i]) for r_i in range(n_rows) if texts[r_i][c_i]]
            max_len = max(lens, default=2)
            # Short week columns like W1..W13 stay compact
            if max_len <= 3:
                w = 0.38 if n_cols >= 12 else 0.55
            else:
                w = min(3.2, max(0.6, math.sqrt(max_len) * 0.32))
            weights.append(w)
        total_w = sum(weights) or 1.0
        col_widths = [usable_w * (w / total_w) for w in weights]

        font_pt = 9.0 if n_cols <= 6 else 8.0 if n_cols <= 11 else 7.0
        table = doc.add_table(rows=n_rows, cols=n_cols)
        table.style = "Table Grid"
        table.autofit = False
        _set_table_col_widths(table, col_widths)

        hdr_idx = _find_header_row_idx(ws, rows, cols)

        for r_i, r in enumerate(rows):
            _set_row_flags(table.rows[r_i], is_header=(hdr_idx is not None and r_i == hdr_idx), cant_split=True)
            for c_i, c in enumerate(cols):
                src_cell = ws.cell(r, c)
                dst_cell = table.cell(r_i, c_i)
                _set_cell_margins(dst_cell, top=35, bottom=35, left=50, right=50)

                val_str = texts[r_i][c_i]
                p = dst_cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                if isinstance(src_cell.value, (int, float)) and not isinstance(src_cell.value, bool):
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                elif src_cell.alignment and src_cell.alignment.horizontal == "center":
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

                run = p.add_run(val_str)
                run.font.name = "Calibri"
                run.font.size = Pt(font_pt)

                fill_hex = _cell_fill_hex(src_cell)
                if fill_hex:
                    _set_cell_shading(dst_cell, fill_hex)

                is_bold = bool(src_cell.font and src_cell.font.bold) or (hdr_idx is not None and r_i == hdr_idx)
                run.font.bold = is_bold
                if fill_hex and _is_dark(fill_hex):
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                elif src_cell.font and src_cell.font.color:
                    c_hex = _rgb_from_openpyxl_color(src_cell.font.color)
                    if c_hex and c_hex != "000000":
                        run.font.color.rgb = RGBColor(
                            int(c_hex[0:2], 16), int(c_hex[2:4], 16), int(c_hex[4:6], 16)
                        )

        # Apply merged cell ranges strictly within visible grid
        for mrange in ws.merged_cells.ranges:
            if (
                mrange.min_row in row_map
                and mrange.max_row in row_map
                and mrange.min_col in col_map
                and mrange.max_col in col_map
            ):
                r1, r2 = row_map[mrange.min_row], row_map[mrange.max_row]
                c1, c2 = col_map[mrange.min_col], col_map[mrange.max_col]
                if r2 > r1 or c2 > c1:
                    try:
                        table.cell(r1, c1).merge(table.cell(r2, c2))
                    except Exception:
                        pass

    doc.save(dest)
    return [dest]
