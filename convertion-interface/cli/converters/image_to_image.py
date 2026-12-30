"""Convert between image formats (PNG, JPG, WEBP, TIFF, BMP) via Pillow."""

from __future__ import annotations

from pathlib import Path

from converters.common import save_pillow_image


def convert(src: Path, dest: Path, target_ext: str) -> list[Path]:
    from PIL import Image

    with Image.open(src) as img:
        save_pillow_image(img, dest, target_ext)
    return [dest]
