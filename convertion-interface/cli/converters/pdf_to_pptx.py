"""Convert PDF pages to PPTX slides via PyMuPDF + python-pptx."""

from __future__ import annotations

from pathlib import Path


def convert(pdf_path: Path, dest: Path, tmp_dir: Path, dpi: int = 200) -> list[Path]:
    import pymupdf
    from pptx import Presentation
    from pptx.util import Inches

    prs = Presentation()
    blank_layout = prs.slide_layouts[6]

    doc = pymupdf.open(pdf_path)
    try:
        if len(doc) == 0:
            raise RuntimeError("PDF has no pages.")

        first_rect = doc[0].rect
        if first_rect.width >= first_rect.height:
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
        else:
            prs.slide_width = Inches(7.5)
            prs.slide_height = Inches(10.0)

        zoom = dpi / 72.0
        matrix = pymupdf.Matrix(zoom, zoom)

        for idx, page in enumerate(doc, start=1):
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            img_path = tmp_dir / f"slide_{idx:03d}.png"
            pix.save(str(img_path))

            slide = prs.slides.add_slide(blank_layout)
            slide_w, slide_h = prs.slide_width, prs.slide_height
            scale = min(slide_w / pix.width, slide_h / pix.height)
            pic_w = int(pix.width * scale)
            pic_h = int(pix.height * scale)
            left = (slide_w - pic_w) // 2
            top = (slide_h - pic_h) // 2
            slide.shapes.add_picture(str(img_path), left, top, width=pic_w, height=pic_h)
    finally:
        doc.close()

    prs.save(dest)
    return [dest]
