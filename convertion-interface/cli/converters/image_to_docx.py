"""Convert an image into a structured DOCX (watermark-aware OCR + table reconstruction or embed)."""

from __future__ import annotations

import io
from pathlib import Path

from converters.common import configure_pytesseract, ocr_img2table_cells, preprocess_for_table_ocr


def _load_rgb_array(src: Path):
    import numpy as np
    from PIL import Image, ImageOps

    with Image.open(src) as raw:
        img = ImageOps.exif_transpose(raw)
        if img.mode in {"RGBA", "LA", "P"}:
            bg = Image.new("RGB", img.size, (255, 255, 255))
            rgba = img.convert("RGBA")
            bg.paste(rgba, mask=rgba.split()[-1])
            img = bg
        elif img.mode != "RGB":
            img = img.convert("RGB")
        return np.array(img)


def _ocr_band(rgb_band) -> str:
    """OCR a horizontal image band, inverting automatically if it is a dark banner."""
    import cv2
    import numpy as np
    import pytesseract

    configure_pytesseract()

    if rgb_band.size == 0 or rgb_band.shape[0] < 12 or rgb_band.shape[1] < 12:
        return ""
    gray = cv2.cvtColor(rgb_band, cv2.COLOR_RGB2GRAY)
    if float(np.median(gray)) < 115.0:
        gray = 255 - gray
    if gray.shape[0] < 80:
        gray = cv2.resize(gray, None, fx=2.0, fy=2.0, interpolation=cv2.INTER_CUBIC)
    padded = cv2.copyMakeBorder(gray, 10, 10, 10, 10, cv2.BORDER_CONSTANT, value=255)
    return pytesseract.image_to_string(padded, lang="eng", config="--psm 6").strip()


def _detect_dark_banner_bottom(rgb_arr) -> int:
    """Return y coordinate where a dark header banner ends (0 if none)."""
    import numpy as np

    h, _ = rgb_arr.shape[:2]
    max_scan = int(h * 0.22)
    row_means = np.mean(rgb_arr[:max_scan], axis=(1, 2))
    # First row must be darkish; scan down until bright background starts
    dark_rows = np.where(row_means < 115.0)[0]
    if len(dark_rows) < 20 or dark_rows[0] > 30:
        return 0
    # Find end of contiguous dark banner allowing a small border gap
    y_end = int(dark_rows[0])
    for y in range(int(dark_rows[0]), max_scan):
        if row_means[y] < 130.0:
            y_end = y
        elif y - y_end > 8:
            break
    return y_end + 1 if y_end > 30 else 0


def _is_ocr_noise_line(line: str) -> bool:
    """Filter obvious QR-code/chart-grid OCR garbage lines like 'E::E::E::E' or 'H N N N E'."""
    s = line.strip()
    if len(s) <= 2 and not any(ch.isdigit() for ch in s):
        return True
    if s.count(":") >= 3 and sum(ch.islower() for ch in s) == 0:
        return True
    tokens = s.split()
    if len(tokens) >= 4 and all(len(t) <= 2 for t in tokens) and all(t.isupper() for t in tokens if t.isalpha()):
        return True
    if len(s) >= 6 and sum(ch == "E" for ch in s) / len(s) >= 0.6:
        return True
    return False


def _add_ocr_paragraphs(doc, text: str, *, is_banner: bool = False) -> None:
    from docx.shared import Pt, RGBColor

    blocks = [b.strip() for b in text.split("\n\n") if b.strip()]
    for b_idx, block in enumerate(blocks):
        lines = [
            " ".join(ln.split())
            for ln in block.splitlines()
            if ln.strip() and not _is_ocr_noise_line(ln)
        ]
        if not lines:
            continue
        if is_banner and b_idx == 0:
            h = doc.add_heading(lines[0], level=1)
            for run in h.runs:
                run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
            for sub in lines[1:]:
                p = doc.add_paragraph(sub)
                p.paragraph_format.space_after = Pt(4)
        else:
            for ln in lines:
                p = doc.add_paragraph(ln)
                p.paragraph_format.space_after = Pt(3)
                for run in p.runs:
                    run.font.size = Pt(10.5)


def _add_word_table(doc, rows: list[list[str]]) -> None:
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls
    from docx.shared import Pt, RGBColor

    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        return
    n_rows = len(rows)
    n_cols = max(len(r) for r in rows)
    tbl = doc.add_table(rows=n_rows, cols=n_cols)
    tbl.style = "Table Grid"
    for r_idx, row in enumerate(rows):
        trPr = tbl.rows[r_idx]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if r_idx == 0:
            trPr.append(OxmlElement("w:tblHeader"))
        for c_idx in range(n_cols):
            val = row[c_idx] if c_idx < len(row) else ""
            cell = tbl.cell(r_idx, c_idx)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            run = p.add_run(val)
            run.font.name = "Calibri"
            run.font.size = Pt(9.5)
            if r_idx == 0:
                tcPr = cell._tc.get_or_add_tcPr()
                tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="1F4E79"/>'))
                run.font.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    doc.add_paragraph()


def convert(src: Path, dest: Path, mode: str = "ocr") -> list[Path]:
    from docx import Document
    from docx.shared import Inches
    from PIL import Image, ImageOps

    doc = Document()
    if mode == "embed":
        with Image.open(src) as raw:
            img = ImageOps.exif_transpose(raw)
            w, _ = img.size
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            buf.seek(0)
        width_in = min(6.5, w / 96.0) if w > 0 else 6.0
        doc.add_picture(buf, width=Inches(max(1.5, width_in)))
        doc.save(dest)
        return [dest]

    arr = _load_rgb_array(src)
    clean_rgb, binary = preprocess_for_table_ocr(arr, remove_watermark=True, deskew=False)
    h_img = clean_rgb.shape[0]
    tables = ocr_img2table_cells(clean_rgb, binary, borderless=False)
    tables.sort(key=lambda item: item[0][1])

    wrote_anything = False
    cursor_y = 0

    banner_end = _detect_dark_banner_bottom(arr)
    if banner_end > 0:
        banner_txt = _ocr_band(arr[0:banner_end, :])
        if banner_txt:
            _add_ocr_paragraphs(doc, banner_txt, is_banner=True)
            wrote_anything = True
        cursor_y = banner_end

    for (tx1, ty1, tx2, ty2), rows in tables:
        if ty1 > cursor_y + 15:
            band_txt = _ocr_band(clean_rgb[cursor_y:ty1, :])
            if band_txt:
                _add_ocr_paragraphs(doc, band_txt)
                wrote_anything = True
        _add_word_table(doc, rows)
        wrote_anything = True
        cursor_y = max(cursor_y, ty2)

    if cursor_y < h_img - 15:
        tail_txt = _ocr_band(clean_rgb[cursor_y:h_img, :])
        if tail_txt:
            _add_ocr_paragraphs(doc, tail_txt)
            wrote_anything = True

    if not wrote_anything:
        doc.add_paragraph("(No text detected via OCR; original image embedded below.)")
        with Image.open(src) as raw:
            img = ImageOps.exif_transpose(raw)
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            buf.seek(0)
        doc.add_picture(buf, width=Inches(6.0))

    doc.save(dest)
    return [dest]
