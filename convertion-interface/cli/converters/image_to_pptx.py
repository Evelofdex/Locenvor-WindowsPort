"""Place an image fitted onto a matching-orientation PowerPoint slide via Pillow + python-pptx."""

from __future__ import annotations

import io
from pathlib import Path


def convert(src: Path, dest: Path) -> list[Path]:
    from PIL import Image, ImageOps
    from pptx import Presentation
    from pptx.util import Inches

    with Image.open(src) as raw_img:
        img = ImageOps.exif_transpose(raw_img)
        w, h = img.size
        buf = io.BytesIO()
        fmt = "PNG" if img.mode in {"RGBA", "LA", "P"} else "PNG"
        img.save(buf, format=fmt)
        buf.seek(0)

    prs = Presentation()
    if w >= h:
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
    else:
        prs.slide_width = Inches(7.5)
        prs.slide_height = Inches(10.0)

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    scale = min(prs.slide_width / max(1, w), prs.slide_height / max(1, h))
    pic_w = int(w * scale)
    pic_h = int(h * scale)
    left = (prs.slide_width - pic_w) // 2
    top = (prs.slide_height - pic_h) // 2
    slide.shapes.add_picture(buf, left, top, width=pic_w, height=pic_h)

    prs.save(dest)
    return [dest]
