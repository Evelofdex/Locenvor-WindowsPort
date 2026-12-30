"""Extract slide tables, native chart datasets, group shapes, and text from PPTX into XLSX."""

from __future__ import annotations

from pathlib import Path

from converters.common import sanitize_sheet_title, style_excel_sheet
from converters.pptx_to_docx import (
    collect_repeated_footers,
    extract_chart_table,
    extract_pptx_table,
    is_footer_or_slidenum,
    iter_shapes_recursive,
    pick_slide_title,
)


def _write_block(ws, start_row: int, rows: list[list[str]], *, merges=None, fills=None, header_rows: int = 1, banner: str | None = None) -> int:
    from openpyxl.styles import Alignment, Font, PatternFill

    r_cur = start_row
    n_cols = max((len(r) for r in rows), default=1)
    if banner:
        ws.cell(row=r_cur, column=1, value=banner)
        if n_cols > 1:
            ws.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=n_cols)
        bc = ws.cell(row=r_cur, column=1)
        bc.font = Font(name="Calibri", size=11, bold=True, color="1F4E79")
        bc.fill = PatternFill(fill_type="solid", fgColor="E9EFF7")
        bc.alignment = Alignment(wrap_text=True, vertical="center")
        r_cur += 1

    data_start = r_cur
    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            ws.cell(row=data_start + r_idx, column=1 + c_idx, value=val)

    for (r0, c0), hx in (fills or {}).items():
        ws.cell(row=data_start + r0, column=1 + c0).fill = PatternFill(fill_type="solid", fgColor=hx)

    for r1, c1, r2, c2 in (merges or []):
        ws.merge_cells(
            start_row=data_start + r1,
            start_column=1 + c1,
            end_row=data_start + r2,
            end_column=1 + c2,
        )

    return data_start + len(rows)


def convert(src: Path, dest: Path) -> list[Path]:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from pptx import Presentation

    prs = Presentation(src)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    slide_h = prs.slide_height or 1
    repeated_footers = collect_repeated_footers(prs)
    existing_names: set[str] = set()

    for idx, slide in enumerate(prs.slides, start=1):
        entries = iter_shapes_recursive(slide.shapes)
        title_text, title_shape = pick_slide_title(slide, entries, idx, slide_h, repeated_footers)
        short = title_text.replace("—", "-").strip()
        sheet_title = sanitize_sheet_title(f"S{idx:02d}_{short}", existing_names, fallback=f"Slide_{idx}")
        ws = wb.create_sheet(title=sheet_title)

        table_blocks = []
        chart_blocks = []
        text_lines: list[str] = []

        title_shape_id = title_shape.shape_id if title_shape is not None else None
        for sh, _, abs_top in entries:
            if title_shape_id is not None and sh.shape_id == title_shape_id:
                continue
            if sh.has_table:
                table_blocks.append(extract_pptx_table(sh.table))
            elif sh.has_chart:
                c_title, c_rows = extract_chart_table(sh.chart)
                if c_rows:
                    chart_blocks.append((c_title, c_rows))
            elif sh.has_text_frame:
                raw = sh.text_frame.text.strip()
                if is_footer_or_slidenum(sh, raw, abs_top, slide_h, idx, repeated_footers):
                    continue
                paras = [p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip()]
                if not paras:
                    continue
                box_w_in = (sh.width / 914400.0) if sh.width else 4.0
                if len(paras) > 1 and box_w_in <= 3.0 and all((p.level or 0) == 0 for p in sh.text_frame.paragraphs):
                    text_lines.append(" ".join(paras))
                else:
                    for p in sh.text_frame.paragraphs:
                        t = p.text.strip()
                        if t:
                            indent = "  " * (p.level or 0)
                            text_lines.append(f"{indent}{t}")

        # Determine if slide has structured tables/charts -> write title banner + structured blocks
        r_cur = 1
        max_cols = 1
        for grid, _, _ in table_blocks:
            max_cols = max(max_cols, max((len(r) for r in grid), default=1))
        for _, c_rows in chart_blocks:
            max_cols = max(max_cols, max((len(r) for r in c_rows), default=1))

        # Write slide title as row 1 header
        ws.cell(row=1, column=1, value=title_text)
        if max_cols > 1:
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_cols)
        tcell = ws.cell(row=1, column=1)
        tcell.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        tcell.fill = PatternFill(fill_type="solid", fgColor="1F4E79")
        tcell.alignment = Alignment(wrap_text=True, vertical="center")
        r_cur = 2

        for grid, merges, fills in table_blocks:
            r_cur = _write_block(ws, r_cur, grid, merges=merges, fills=fills)
            r_cur += 1

        for c_title, c_rows in chart_blocks:
            r_cur = _write_block(ws, r_cur, c_rows, banner=f"Chart: {c_title}")
            r_cur += 1

        if text_lines:
            if table_blocks or chart_blocks:
                ws.cell(row=r_cur, column=1, value="Slide Text")
                if max_cols > 1:
                    ws.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=max_cols)
                sc = ws.cell(row=r_cur, column=1)
                sc.font = Font(name="Calibri", size=11, bold=True, color="1F4E79")
                sc.fill = PatternFill(fill_type="solid", fgColor="E9EFF7")
                r_cur += 1
            for line in text_lines:
                ws.cell(row=r_cur, column=1, value=line)
                if max_cols > 1:
                    ws.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=max_cols)
                r_cur += 1

        style_excel_sheet(
            ws,
            header_rows=1,
            has_header=True,
            preserve_fills=True,
            min_col_width=12,
            max_col_width=65,
            freeze_header=False,
        )

    if not wb.sheetnames:
        wb.create_sheet(title="Sheet1")

    wb.save(dest)
    return [dest]
