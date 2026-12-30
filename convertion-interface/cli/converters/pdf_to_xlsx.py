"""Convert PDF (digital, scanned, or hybrid) to styled XLSX with per-page handling."""

from __future__ import annotations

import re
from pathlib import Path

from converters.common import (
    configure_pytesseract,
    ocr_img2table_cells,
    pdf_page_is_scanned,
    preprocess_for_table_ocr,
    sanitize_sheet_title,
    style_excel_sheet,
)


def _cell_horizontal_text(page, rect) -> str:
    """Extract only upright/horizontal text spans within a cell rect (ignores diagonal watermarks)."""
    import pymupdf

    if rect is None:
        return ""
    clip = pymupdf.Rect(rect)
    data = page.get_text("dict", clip=clip)
    lines_out: list[str] = []
    for block in data.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            dx, dy = line.get("dir", (1.0, 0.0))
            if abs(dx) < 0.9:
                continue
            spans_txt = []
            for sp in line.get("spans", []):
                # Skip huge pale watermark characters if any happen to be horizontal
                if sp.get("size", 10) >= 36:
                    continue
                t = sp.get("text", "")
                if t:
                    spans_txt.append(t)
            joined = "".join(spans_txt).strip()
            if joined:
                lines_out.append(joined)
    return " ".join(lines_out).strip()


def _detect_caption(page, table_bbox: tuple[float, float, float, float], fallback: str) -> str:
    """Look for a short caption line right above table_bbox to name the Excel sheet."""
    import pymupdf

    x0, y0, x1, _ = table_bbox
    search_rect = pymupdf.Rect(max(0, x0 - 10), max(0, y0 - 42), x1 + 20, max(0, y0 - 1))
    txt = page.get_text("text", clip=search_rect).strip()
    if not txt:
        return fallback
    last_line = [ln.strip() for ln in txt.splitlines() if ln.strip()][-1]
    # Clean "Table 2.1 · Monthly production & defects (ruled table)" -> "Monthly production"
    cleaned = re.sub(r"^Table\s+[\d.]+\s*[·•—–:-]\s*", "", last_line, flags=re.IGNORECASE)
    cleaned = re.sub(r"\([^)]*\)", "", cleaned).strip()
    cleaned = re.sub(r"^Annex\s+[A-Z]\s*[—–-]\s*", "Annex ", cleaned, flags=re.IGNORECASE)
    return cleaned or fallback


def _trim_empty_grid(rows: list[list[str]]) -> list[list[str]]:
    # Trim empty rows
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        return []
    n_cols = max(len(r) for r in rows)
    rows = [r + [""] * (n_cols - len(r)) for r in rows]
    keep_cols = [c for c in range(n_cols) if any(rows[r][c].strip() for r in range(len(rows)))]
    if not keep_cols:
        return []
    return [[rows[r][c] for c in keep_cols] for r in range(len(rows))]


def _detect_two_row_merges(rows: list[list[str]]) -> tuple[int, list[tuple[int, int, int, int]]]:
    """
    Detect common 2-row grouped headers like:
      ['Site', 'TDS (ppm)', '', 'Flow (L/min)', '', 'Outcome', '']
      ['',     'Inlet',     'Outlet', 'Rated', 'Measured', 'Rejection', 'Status']
    Returns (header_rows, merges_1based).
    """
    if len(rows) < 3:
        return 1, []
    r0, r1 = rows[0], rows[1]
    n_cols = len(r0)
    has_blank_span_in_r0 = any(c.strip() == "" for c in r0)
    has_blank_in_r1 = r0[0].strip() != "" and r1[0].strip() == ""
    if not (has_blank_span_in_r0 and sum(1 for c in r0 if c.strip()) < n_cols):
        return 1, []

    merges: list[tuple[int, int, int, int]] = []
    if has_blank_in_r1:
        merges.append((1, 1, 2, 1))
    c = 1 if has_blank_in_r1 else 0
    while c < n_cols:
        if r0[c].strip():
            end = c
            while end + 1 < n_cols and r0[end + 1].strip() == "":
                end += 1
            if end > c:
                merges.append((1, c + 1, 1, end + 1))
            elif r1[c].strip() == "":
                merges.append((1, c + 1, 2, c + 1))
            c = end + 1
        else:
            c += 1
    if merges:
        return 2, merges
    return 1, []


def _write_table_sheet(wb, title: str, rows: list[list[str]], *, has_header: bool = True) -> None:
    ws = wb.create_sheet(title=title)
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)

    header_rows, merges = _detect_two_row_merges(rows) if has_header else (1, [])
    for r1, c1, r2, c2 in merges:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)

    style_excel_sheet(
        ws,
        header_rows=header_rows,
        has_header=has_header,
        freeze_header=has_header and len(rows) > header_rows,
    )


def convert(pdf_path: Path, dest: Path, is_scanned: bool = False) -> list[Path]:
    import numpy as np
    import openpyxl
    import pymupdf
    import pytesseract
    from PIL import Image

    configure_pytesseract()

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    existing_names: set[str] = set()

    doc = pymupdf.open(pdf_path)
    try:
        for page_idx, page in enumerate(doc, start=1):
            if pdf_page_is_scanned(page):
                pix = page.get_pixmap(dpi=300, alpha=False)
                arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
                clean_rgb, binary = preprocess_for_table_ocr(arr, remove_watermark=False, deskew=True)
                found = ocr_img2table_cells(clean_rgb, binary, borderless=False)
                if not found:
                    found = ocr_img2table_cells(clean_rgb, binary, borderless=True)

                if found:
                    for t_idx, (_, raw_rows) in enumerate(found, start=1):
                        rows = _trim_empty_grid(raw_rows)
                        if len(rows) < 2:
                            continue
                        title = sanitize_sheet_title(f"P{page_idx}_Scanned_T{t_idx}", existing_names)
                        _write_table_sheet(wb, title, rows, has_header=True)
                else:
                    # Fallback to OCR text lines if scanned page has no table
                    img = Image.fromarray(clean_rgb)
                    text = pytesseract.image_to_string(img, lang="eng")
                    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
                    if lines:
                        title = sanitize_sheet_title(f"P{page_idx}_OCR_Text", existing_names)
                        _write_table_sheet(wb, title, [["Text"], *[[ln] for ln in lines]], has_header=True)
                continue

            # Digital page: PyMuPDF lines_strict catches ruled + borderless whitespace-aligned tables cleanly
            found_tabs = page.find_tables(strategy="lines_strict").tables
            t_num = 0
            plumber_tabs = None
            for tbl_idx, tbl in enumerate(found_tabs):
                # If a data row (after row 1) has None gaps, PyMuPDF lost vertical gridlines
                # (e.g. diagonal watermark crossing Annex B row A08) -> fall back to pdfplumber
                has_broken_data_row = any(
                    any(c is None for c in row_obj.cells)
                    for row_obj in tbl.rows[2:]
                )
                rows_raw: list[list[str]] = []
                if has_broken_data_row:
                    if plumber_tabs is None:
                        import pdfplumber

                        with pdfplumber.open(pdf_path) as ppdf:
                            plumber_tabs = ppdf.pages[page_idx - 1].extract_tables() or []
                    if tbl_idx < len(plumber_tabs) and plumber_tabs[tbl_idx]:
                        rows_raw = [
                            ["" if c is None else str(c).strip() for c in r]
                            for r in plumber_tabs[tbl_idx]
                        ]
                if not rows_raw:
                    for row_obj in tbl.rows:
                        row_vals: list[str] = []
                        for cell_rect in row_obj.cells:
                            row_vals.append(_cell_horizontal_text(page, cell_rect))
                        rows_raw.append(row_vals)
                rows = _trim_empty_grid(rows_raw)
                if len(rows) < 2 or max(len(r) for r in rows) < 2:
                    continue
                t_num += 1
                caption = _detect_caption(page, tbl.bbox, f"Table{t_num}")
                is_kv = page_idx == 1 and max(len(r) for r in rows) == 2 and t_num == 1
                title = sanitize_sheet_title(f"P{page_idx}_{caption}", existing_names)
                _write_table_sheet(wb, title, rows, has_header=not is_kv)

        if not wb.sheetnames:
            for page_idx, page in enumerate(doc, start=1):
                lines = [ln.strip() for ln in (page.get_text("text") or "").splitlines() if ln.strip()]
                if lines:
                    title = sanitize_sheet_title(f"Page_{page_idx}", existing_names)
                    _write_table_sheet(wb, title, [["Text"], *[[ln] for ln in lines]], has_header=True)
    finally:
        doc.close()

    if not wb.sheetnames:
        ws = wb.create_sheet(title="Sheet1")
        ws.append(["(No extractable text or tables found)"])

    wb.save(dest)
    return [dest]
