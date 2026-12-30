"""Rasterize PDF pages into image file(s) via PyMuPDF + Pillow."""

from __future__ import annotations

import shutil
from pathlib import Path

from converters.common import save_pillow_image
from formats import unique_path


def convert(
    pdf_path: Path,
    dest: Path,
    target_ext: str,
    dpi: int = 200,
    overwrite: bool = False,
) -> list[Path]:
    import pymupdf
    from PIL import Image

    doc = pymupdf.open(pdf_path)
    try:
        page_count = len(doc)
        if page_count == 0:
            raise RuntimeError("PDF has no pages.")

        zoom = dpi / 72.0
        matrix = pymupdf.Matrix(zoom, zoom)
        outputs: list[Path] = []

        if page_count == 1:
            pix = doc[0].get_pixmap(matrix=matrix, alpha=False)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            save_pillow_image(img, dest, target_ext)
            outputs.append(dest)
            return outputs

        base_folder = dest.parent / f"{dest.stem}_pages"
        if overwrite:
            if base_folder.exists():
                shutil.rmtree(base_folder)
            out_folder = base_folder
        else:
            out_folder = unique_path(base_folder)
        out_folder.mkdir(parents=True, exist_ok=True)
        for idx, page in enumerate(doc, start=1):
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            page_path = out_folder / f"page_{idx:03d}{target_ext}"
            save_pillow_image(img, page_path, target_ext)
            outputs.append(page_path)
        return outputs
    finally:
        doc.close()
