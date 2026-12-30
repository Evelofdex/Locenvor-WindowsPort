"""Wrap an image losslessly into a PDF via img2pdf (with lossless PNG alpha-flattening fallback)."""

from __future__ import annotations

from pathlib import Path

from converters.common import save_pillow_image


def convert(src: Path, dest: Path, tmp_dir: Path) -> list[Path]:
    import img2pdf
    from PIL import Image, ImageOps

    # Handle EXIF-oriented photos first if needed
    work_src = src
    try:
        with Image.open(src) as img:
            exif = img.getexif()
            orient = exif.get(274, 1) if exif else 1
            if orient != 1:
                rotated = ImageOps.exif_transpose(img)
                rot_path = tmp_dir / f"{src.stem}_rot.png"
                save_pillow_image(rotated, rot_path, ".png")
                work_src = rot_path
    except Exception:
        pass

    try:
        with dest.open("wb") as fh:
            fh.write(img2pdf.convert(str(work_src)))
        return [dest]
    except Exception:
        # Lossless RGB PNG fallback (flattens RGBA/LA/P onto white without JPEG ringing artifacts)
        flat_path = tmp_dir / f"{src.stem}_flat.png"
        with Image.open(work_src) as img:
            out = ImageOps.exif_transpose(img)
            if out.mode in {"RGBA", "LA", "P"}:
                bg = Image.new("RGB", out.size, (255, 255, 255))
                rgba = out.convert("RGBA")
                bg.paste(rgba, mask=rgba.split()[-1])
                out = bg
            elif out.mode != "RGB":
                out = out.convert("RGB")
            out.save(flat_path, format="PNG")
        with dest.open("wb") as fh:
            fh.write(img2pdf.convert(str(flat_path)))
        return [dest]
