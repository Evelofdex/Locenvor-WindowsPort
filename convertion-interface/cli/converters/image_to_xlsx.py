"""Extract tables/text from an image into styled XLSX via watermark-aware OCR + img2table."""

from __future__ import annotations

from pathlib import Path

from converters.common import (
    configure_pytesseract,
    ocr_img2table_cells,
    preprocess_for_table_ocr,
    sanitize_sheet_title,
    style_excel_sheet,
)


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


def convert(src: Path, dest: Path) -> list[Path]:
    import openpyxl
    import pytesseract
    from PIL import Image

    configure_pytesseract()

    arr = _load_rgb_array(src)
    clean_rgb, binary = preprocess_for_table_ocr(arr, remove_watermark=True, deskew=False)

    # Prefer bordered tables first so bar/pie charts do not become junk tables
    found = ocr_img2table_cells(clean_rgb, binary, borderless=False)
    if not found:
        found = ocr_img2table_cells(clean_rgb, binary, borderless=True)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    existing: set[str] = set()

    for idx, (_, rows) in enumerate(found, start=1):
        rows = [r for r in rows if any(c.strip() for c in r)]
        if len(rows) < 2:
            continue
        title = sanitize_sheet_title(f"Table_{idx}", existing)
        ws = wb.create_sheet(title=title)
        for row in rows:
            ws.append(row)
        style_excel_sheet(ws, header_rows=1, has_header=True, freeze_header=True)

    if not wb.sheetnames:
        ws = wb.create_sheet(title="OCR_Text")
        ws.append(["Text"])
        text = pytesseract.image_to_string(Image.fromarray(clean_rgb), lang="eng")
        lines = [line.strip() for line in text.splitlines() if line.strip()]
        if lines:
            for line in lines:
                ws.append([line])
        else:
            ws.append(["(No tables or text detected via OCR)"])
        style_excel_sheet(ws, header_rows=1, has_header=True)

    wb.save(dest)
    return [dest]
