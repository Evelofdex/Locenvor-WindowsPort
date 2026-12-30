"""Shared low-level conversion primitives (LibreOffice, Pillow, PDF inspection, OCR)."""

from __future__ import annotations

import re
import subprocess
import sys
from datetime import date, datetime
from pathlib import Path

from formats import pillow_format_name

_PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import win_env  # noqa: E402

win_env.inject_external_tools_to_path()


def configure_pytesseract() -> None:
    """Point pytesseract at the discovered Windows Tesseract binary."""
    import pytesseract

    win_env.inject_external_tools_to_path()
    tess = win_env.find_tesseract()
    if tess:
        pytesseract.pytesseract.tesseract_cmd = tess


def libreoffice_convert(src: Path, target_fmt: str, out_dir: Path, profile_dir: Path) -> Path:
    soffice = win_env.find_libreoffice()
    if not soffice:
        raise RuntimeError(
            "LibreOffice (soffice) is not installed. Run 'python check_deps.py' to install it."
        )

    cmd = [
        soffice,
        "--headless",
        "--nologo",
        "--nofirststartwizard",
        f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
        "--convert-to",
        target_fmt,
        "--outdir",
        str(out_dir),
        str(src),
    ]
    proc = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        check=False,
        **win_env.no_window_kwargs(),
    )
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout).strip()
        raise RuntimeError(f"LibreOffice conversion failed: {err or f'exit {proc.returncode}'}")

    expected = out_dir / f"{src.stem}.{target_fmt}"
    if expected.is_file():
        return expected

    matches = sorted(out_dir.glob(f"*.{target_fmt}"))
    if matches:
        return matches[0]
    raise RuntimeError(f"LibreOffice did not produce a .{target_fmt} output file.")


def save_pillow_image(img, dest: Path, target_ext: str) -> None:
    from PIL import Image, ImageOps

    fmt = pillow_format_name(target_ext)
    out_img = ImageOps.exif_transpose(img)
    if fmt in {"JPEG", "BMP"}:
        if out_img.mode in {"RGBA", "LA", "P"}:
            bg = Image.new("RGB", out_img.size, (255, 255, 255))
            rgba = out_img.convert("RGBA")
            bg.paste(rgba, mask=rgba.split()[-1])
            out_img = bg
        elif out_img.mode != "RGB":
            out_img = out_img.convert("RGB")
    elif out_img.mode == "CMYK" and fmt == "PNG":
        out_img = out_img.convert("RGB")

    save_kwargs = {"quality": 92} if fmt in {"JPEG", "WEBP"} else {}
    out_img.save(dest, format=fmt, **save_kwargs)


def extracted_table_rows(table) -> list[list[str]]:
    """Extract rows from an img2table ExtractedTable without requiring pandas."""
    rows: list[list[str]] = []
    for row_idx in sorted(table.content.keys()):
        cells = table.content[row_idx]
        rows.append(["" if cell.value is None else str(cell.value).strip() for cell in cells])
    return rows


def pdf_has_text(pdf_path: Path) -> bool:
    import pymupdf

    doc = pymupdf.open(pdf_path)
    try:
        for page in doc:
            if page.get_text("text").strip():
                return True
        return False
    finally:
        doc.close()


def pdf_page_is_scanned(page) -> bool:
    """Return True if a PyMuPDF page appears to be image-only (scanned)."""
    return len(page.get_text("text").strip()) < 20 and len(page.get_images()) > 0


def pdf_scanned_page_indices(pdf_path: Path) -> list[int]:
    """Return 0-based indices of scanned image-only pages in a PDF."""
    import pymupdf

    doc = pymupdf.open(pdf_path)
    try:
        return [idx for idx, page in enumerate(doc) if pdf_page_is_scanned(page)]
    finally:
        doc.close()


def ocr_pdf(pdf_path: Path, out_pdf: Path, skip_text: bool = False, deskew: bool = True) -> Path:
    import ocrmypdf

    win_env.inject_external_tools_to_path()
    kwargs = {
        "language": "eng",
        "progress_bar": False,
        "deskew": deskew,
    }
    if skip_text:
        kwargs["skip_text"] = True
    else:
        kwargs["force_ocr"] = True

    ocrmypdf.ocr(str(pdf_path), str(out_pdf), **kwargs)
    return out_pdf


def preprocess_for_table_ocr(
    rgb_arr,
    *,
    remove_watermark: bool = False,
    deskew: bool = True,
):
    """
    Preprocess an RGB numpy image for img2table geometry detection + Tesseract cell OCR.
    Returns (clean_rgb, binary_for_grid).
    """
    import cv2
    import numpy as np

    clean = rgb_arr.copy()
    if remove_watermark:
        # Whiten pale pastel / pink / light-gray watermarks while preserving dark text & table borders
        min_ch = np.min(clean, axis=2)
        clean[min_ch > 160] = 255

    gray = cv2.cvtColor(clean, cv2.COLOR_RGB2GRAY)

    if deskew:
        edges = cv2.Canny(gray, 50, 150, apertureSize=3)
        lines = cv2.HoughLinesP(edges, 1, np.pi / 1800, 150, minLineLength=150, maxLineGap=20)
        angles: list[float] = []
        if lines is not None:
            for x1, y1, x2, y2 in lines.reshape(-1, 4):
                ang = float(np.degrees(np.arctan2(y2 - y1, x2 - x1)))
                if abs(ang) < 15.0:
                    angles.append(ang)
        skew = float(np.median(angles)) if angles else 0.0
        if abs(skew) > 0.25:
            h, w = gray.shape
            M = cv2.getRotationMatrix2D((w / 2.0, h / 2.0), skew, 1.0)
            clean = cv2.warpAffine(
                clean,
                M,
                (w, h),
                flags=cv2.INTER_CUBIC,
                borderMode=cv2.BORDER_CONSTANT,
                borderValue=(255, 255, 255),
            )
            gray = cv2.cvtColor(clean, cv2.COLOR_RGB2GRAY)

    blur = cv2.GaussianBlur(gray, (3, 3), 0)
    _, binary = cv2.threshold(blur, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    return clean, binary


def _strip_border_edges(gray_crop) -> object:
    """Clear dark table-border pixels touching the outer edges of a cell crop."""
    import numpy as np

    if gray_crop.size == 0:
        return gray_crop
    h, w = gray_crop.shape[:2]
    out = gray_crop.copy()
    # Strip any row/col near the outer 6px that is mostly dark border line
    band = min(6, max(1, h // 8))
    for y in range(band):
        if np.mean(out[y, :] < 150) > 0.55:
            out[y, :] = 255
    for y in range(h - 1, h - 1 - band, -1):
        if y >= 0 and np.mean(out[y, :] < 150) > 0.55:
            out[y, :] = 255
    cband = min(6, max(1, w // 8))
    for x in range(cband):
        if np.mean(out[:, x] < 150) > 0.55:
            out[:, x] = 255
    for x in range(w - 1, w - 1 - cband, -1):
        if x >= 0 and np.mean(out[:, x] < 150) > 0.55:
            out[:, x] = 255
    return out


def ocr_img2table_cells(
    clean_rgb,
    binary_for_grid,
    *,
    borderless: bool = False,
) -> list[tuple[tuple[int, int, int, int], list[list[str]]]]:
    """
    Detect table geometry using img2table (ocr=None) and OCR each cell crop via
    pytesseract with border-stripping, dark-header inversion, upscaling, and padding.
    Returns list of ((x1, y1, x2, y2), rows_2d).
    """
    import tempfile
    import cv2
    import numpy as np
    import pytesseract
    from img2table.document import Image as Img2TableImage

    configure_pytesseract()

    results: list[tuple[tuple[int, int, int, int], list[list[str]]]] = []
    with tempfile.TemporaryDirectory(prefix="tblocr_", ignore_cleanup_errors=True) as td:
        grid_path = Path(td) / "grid.png"
        cv2.imwrite(str(grid_path), binary_for_grid)
        tabs = Img2TableImage(src=str(grid_path)).extract_tables(
            ocr=None,
            implicit_rows=True,
            borderless_tables=borderless,
        )

    h_img, w_img = clean_rgb.shape[:2]
    for tbl in tabs:
        row_keys = sorted(tbl.content.keys())
        if len(row_keys) < 2:
            continue

        # Find a reference row with distinct column bboxes so merged dark header rows
        # (where white dividers fooled img2table into one wide bbox) get split per column.
        col_x_spans: list[tuple[int, int]] | None = None
        for rk in row_keys:
            cells_r = tbl.content[rk]
            distinct = {(c.bbox.x1, c.bbox.x2) for c in cells_r}
            if len(distinct) == len(cells_r) and len(cells_r) >= 2:
                col_x_spans = [(c.bbox.x1, c.bbox.x2) for c in cells_r]
                break

        rows_2d: list[list[str]] = []
        non_empty_cells = 0
        total_cells = 0
        for rk in row_keys:
            cells_r = tbl.content[rk]
            row_vals: list[str] = []
            # Detect row where img2table returned duplicate wide bbox across all columns
            all_same_bbox = (
                len(cells_r) >= 2
                and len({(c.bbox.x1, c.bbox.x2) for c in cells_r}) == 1
                and col_x_spans is not None
                and len(col_x_spans) == len(cells_r)
            )
            for c_idx, cell in enumerate(cells_r):
                total_cells += 1
                b = cell.bbox
                bx1, bx2 = col_x_spans[c_idx] if all_same_bbox and col_x_spans else (b.x1, b.x2)
                by1, by2 = b.y1, b.y2
                cw = max(0, bx2 - bx1)
                ch = max(0, by2 - by1)
                if cw < 6 or ch < 6:
                    row_vals.append("")
                    continue
                pad = min(6, max(2, int(min(cw, ch) * 0.08)))
                x1 = max(0, min(w_img - 1, bx1 + pad))
                y1 = max(0, min(h_img - 1, by1 + pad))
                x2 = max(x1 + 1, min(w_img, bx2 - pad))
                y2 = max(y1 + 1, min(h_img, by2 - pad))
                crop_rgb = clean_rgb[y1:y2, x1:x2]
                gray = cv2.cvtColor(crop_rgb, cv2.COLOR_RGB2GRAY)
                if float(np.median(gray)) < 130.0:
                    # Dark header cell with light text -> invert so Tesseract sees dark-on-light
                    gray = 255 - gray
                else:
                    gray = _strip_border_edges(gray)
                if gray.shape[0] < 60:
                    gray = cv2.resize(gray, None, fx=2.0, fy=2.0, interpolation=cv2.INTER_CUBIC)
                # Gentle white border improves Tesseract psm 6 accuracy on single-word cells
                padded = cv2.copyMakeBorder(gray, 12, 12, 12, 12, cv2.BORDER_CONSTANT, value=255)
                raw = pytesseract.image_to_string(padded, lang="eng", config="--psm 6")
                txt = " ".join(raw.split())
                # Strip lone stray border artifacts at ends
                txt = re.sub(r"^[\|\[\]\{\}\\]\s+", "", txt)
                txt = re.sub(r"\s+[\|\[\]\{\}\\]$", "", txt)
                if txt:
                    non_empty_cells += 1
                row_vals.append(txt)
            rows_2d.append(row_vals)

        non_empty_rows = sum(1 for r in rows_2d if any(c.strip() for c in r))
        if non_empty_rows < 2 or (total_cells > 0 and non_empty_cells / total_cells < 0.25):
            continue
        tb = tbl.bbox
        results.append(((tb.x1, tb.y1, tb.x2, tb.y2), rows_2d))

    return results


_INVALID_SHEET_CHARS = re.compile(r"[:\\/?*\[\]]")


def sanitize_sheet_title(name: str, existing: set[str], fallback: str = "Sheet") -> str:
    """Return a unique, Excel-safe worksheet title (<= 31 chars)."""
    cleaned = _INVALID_SHEET_CHARS.sub(" ", (name or "").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" '")
    if not cleaned:
        cleaned = fallback
    base = cleaned[:31]
    if base not in existing:
        existing.add(base)
        return base
    idx = 2
    while True:
        suffix = f"_{idx}"
        candidate = f"{cleaned[: 31 - len(suffix)]}{suffix}"
        if candidate not in existing:
            existing.add(candidate)
            return candidate
        idx += 1


def _estimate_line_count(text: str, col_width: float) -> int:
    if not text:
        return 1
    usable = max(8.0, col_width - 2.0)
    total = 0
    for line in text.splitlines() or [""]:
        total += max(1, (len(line) + int(usable) - 1) // int(usable))
    return total


def style_excel_sheet(
    ws,
    *,
    header_rows: int = 1,
    has_header: bool = True,
    preserve_fills: bool = False,
    min_col_width: int = 10,
    max_col_width: int = 55,
    freeze_header: bool = False,
) -> None:
    """Apply readable borders, header styling, wrap text, column widths, and row heights."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    max_row = ws.max_row
    max_col = ws.max_column
    if max_row == 0 or max_col == 0:
        return

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(fill_type="solid", fgColor="1F4E79")
    alt_fill = PatternFill(fill_type="solid", fgColor="F5F8FC")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1F1F1F")

    # Track merged cell spans so merged text does not blow up a single column
    merged_widths: dict[tuple[int, int], tuple[int, int]] = {}
    for mrange in ws.merged_cells.ranges:
        merged_widths[(mrange.min_row, mrange.min_col)] = (
            mrange.max_row - mrange.min_row + 1,
            mrange.max_col - mrange.min_col + 1,
        )

    def _has_real_fill(cell) -> bool:
        fill = cell.fill
        if not fill or not fill.fill_type or fill.fill_type == "none":
            return False
        color = fill.fgColor
        if not color or color.type != "rgb":
            return False
        rgb = (color.rgb or "").upper()
        return rgb not in {"", "00000000", "FFFFFFFF", "FF000000"}

    def _is_dark_rgb(rgb_str: str | None) -> bool:
        if not rgb_str or len(rgb_str) < 6:
            return False
        hex_part = rgb_str[-6:]
        try:
            r, g, b = int(hex_part[0:2], 16), int(hex_part[2:4], 16), int(hex_part[4:6], 16)
        except ValueError:
            return False
        return (0.299 * r + 0.587 * g + 0.114 * b) < 140

    col_widths = [float(min_col_width)] * max_col

    for r in range(1, max_row + 1):
        is_hdr = has_header and r <= header_rows
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            cell.alignment = Alignment(
                wrap_text=True,
                vertical="center" if is_hdr else "top",
                horizontal=cell.alignment.horizontal if cell.alignment and cell.alignment.horizontal else "left",
            )
            has_fill = _has_real_fill(cell)
            if is_hdr:
                if not (preserve_fills and has_fill):
                    cell.fill = header_fill
                    cell.font = header_font
                else:
                    fg = (cell.fill.fgColor.rgb or "") if cell.fill and cell.fill.fgColor else ""
                    txt_color = "FFFFFF" if _is_dark_rgb(fg) else "1F1F1F"
                    cell.font = Font(name="Calibri", size=11, bold=True, color=txt_color)
            else:
                if not (preserve_fills and has_fill) and (r % 2 == 1 and max_row > 3):
                    cell.fill = alt_fill
                if not (cell.font and cell.font.bold):
                    cell.font = body_font

            val = cell.value
            if val is None:
                continue
            text = str(val)
            longest_line = max((len(line) for line in text.splitlines()), default=0)
            needed = longest_line + 3.5
            _, col_span = merged_widths.get((r, c), (1, 1))
            if col_span > 1:
                per_col = needed / col_span
                for off in range(col_span):
                    if c - 1 + off < max_col:
                        col_widths[c - 1 + off] = max(col_widths[c - 1 + off], per_col)
            else:
                col_widths[c - 1] = max(col_widths[c - 1], needed)

    for c_idx, width in enumerate(col_widths, start=1):
        clamped = max(min_col_width, min(max_col_width, round(width, 1)))
        ws.column_dimensions[get_column_letter(c_idx)].width = clamped
        col_widths[c_idx - 1] = clamped

    for r in range(1, max_row + 1):
        max_lines = 1
        for c in range(1, max_col + 1):
            val = ws.cell(row=r, column=c).value
            if val is None:
                continue
            row_span, col_span = merged_widths.get((r, c), (1, 1))
            if row_span > 1:
                continue
            span_width = sum(col_widths[c - 1 : c - 1 + col_span])
            lines = _estimate_line_count(str(val), span_width)
            if lines > max_lines:
                max_lines = lines
        base_h = 22.0 if (has_header and r <= header_rows) else 16.5
        ws.row_dimensions[r].height = min(220.0, max(base_h, max_lines * 14.5 + 6.0))

    if freeze_header and has_header and max_row > header_rows:
        ws.freeze_panes = f"A{header_rows + 1}"


def format_excel_value(val, number_format: str | None = None) -> str:
    """Format an openpyxl cell value neatly using its Excel number_format."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, datetime):
        fmt = (number_format or "").lower()
        if "h" in fmt or "s" in fmt:
            return val.strftime("%Y-%m-%d %H:%M:%S")
        return val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, (int, float)):
        fmt = number_format or ""
        fmt_low = fmt.lower()
        if "%" in fmt:
            m = re.search(r"0\.(0+)%", fmt)
            dec = len(m.group(1)) if m else 0
            return f"{val * 100:.{dec}f}%"
        if "e+" in fmt_low or "e-" in fmt_low:
            m = re.search(r"0\.(0+)[eE]", fmt)
            dec = len(m.group(1)) if m else 2
            return f"{val:.{dec}E}"
        if "$" in fmt:
            has_cents = ".00" in fmt
            abs_v = abs(val)
            formatted = f"${abs_v:,.2f}" if has_cents else f"${abs_v:,.0f}"
            if val < 0:
                return f"({formatted})" if "(" in fmt else f"-{formatted}"
            return formatted
        if isinstance(val, float):
            if abs(val - round(val)) < 1e-9:
                return f"{int(round(val)):,}" if "," in fmt else str(int(round(val)))
            m = re.search(r"0\.(0+)", fmt)
            if m:
                dec = len(m.group(1))
                return f"{val:,.{dec}f}" if "," in fmt else f"{val:.{dec}f}"
            return f"{val:,.2f}" if "," in fmt else f"{val:g}"
        return f"{val:,}" if "," in fmt else str(val)
    return str(val).strip()


def prepare_xlsx_for_pdf(src: Path, tmp_dir: Path) -> Path:
    """
    Create a non-destructive temp copy of an XLSX with fit-to-width page setup
    (and landscape orientation for wide sheets / sheets with charts) so LibreOffice
    does not split sheets horizontally across multiple pages.
    Patches worksheet XML directly via lxml so namespaces, charts, formulas,
    cached values, and conditional formatting remain intact.
    """
    import zipfile
    from lxml import etree

    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    out_xlsx = tmp_dir / f"{src.stem}_print.xlsx"

    def _tag(local: str) -> str:
        return f"{{{ns_main}}}{local}"

    def _col_to_idx(col_str: str) -> int:
        idx = 0
        for ch in col_str:
            if ch.isalpha():
                idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
        return idx

    def _is_wide_sheet(root, has_drawing: bool) -> bool:
        if has_drawing:
            return True
        dim = root.find(_tag("dimension"))
        if dim is not None and dim.get("ref"):
            ref = dim.get("ref")
            end = ref.split(":")[-1]
            col_letters = "".join(ch for ch in end if ch.isalpha())
            if _col_to_idx(col_letters) > 6:
                return True
        return False

    # OOXML worksheet element order requires pageMargins & pageSetup near the end,
    # before headerFooter/drawing/legacyDrawing/tableParts/extLst.
    _AFTER_PAGE_SETUP = {
        _tag("headerFooter"),
        _tag("rowBreaks"),
        _tag("colBreaks"),
        _tag("customProperties"),
        _tag("cellWatches"),
        _tag("ignoredErrors"),
        _tag("smartTags"),
        _tag("drawing"),
        _tag("legacyDrawing"),
        _tag("legacyDrawingHF"),
        _tag("picture"),
        _tag("oleObjects"),
        _tag("controls"),
        _tag("webPublishItems"),
        _tag("tableParts"),
        _tag("extLst"),
    }

    def _insert_ordered(root, elem, stop_tags: set[str]) -> None:
        for idx, child in enumerate(root):
            if child.tag in stop_tags:
                root.insert(idx, elem)
                return
        root.append(elem)

    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(out_xlsx, "w", zipfile.ZIP_DEFLATED) as zout:
        names = set(zin.namelist())
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename.startswith("xl/worksheets/sheet") and info.filename.endswith(".xml"):
                base = info.filename.rsplit("/", 1)[-1]
                rels_path = f"xl/worksheets/_rels/{base}.rels"
                has_drawing = False
                if rels_path in names:
                    rels_text = zin.read(rels_path).decode("utf-8", errors="ignore")
                    if "relationships/drawing" in rels_text:
                        has_drawing = True
                try:
                    root = etree.fromstring(data)
                except etree.XMLSyntaxError:
                    zout.writestr(info.filename, data)
                    continue

                # Ensure sheetPr/pageSetUpPr[@fitToPage="1"]
                sheet_pr = root.find(_tag("sheetPr"))
                if sheet_pr is None:
                    sheet_pr = etree.Element(_tag("sheetPr"))
                    root.insert(0, sheet_pr)
                psup = sheet_pr.find(_tag("pageSetUpPr"))
                if psup is None:
                    psup = etree.SubElement(sheet_pr, _tag("pageSetUpPr"))
                psup.set("fitToPage", "1")

                # Tighter balanced margins
                margins = root.find(_tag("pageMargins"))
                if margins is None:
                    margins = etree.Element(_tag("pageMargins"))
                    _insert_ordered(root, margins, {_tag("pageSetup"), *_AFTER_PAGE_SETUP})
                margins.set("left", "0.3")
                margins.set("right", "0.3")
                margins.set("top", "0.4")
                margins.set("bottom", "0.4")
                margins.set("header", "0.2")
                margins.set("footer", "0.2")

                # Configure pageSetup fitToWidth=1, fitToHeight=0 (auto pages tall)
                page_setup = root.find(_tag("pageSetup"))
                if page_setup is None:
                    page_setup = etree.Element(_tag("pageSetup"))
                    _insert_ordered(root, page_setup, _AFTER_PAGE_SETUP)
                page_setup.set("fitToWidth", "1")
                page_setup.set("fitToHeight", "0")
                page_setup.set("orientation", "landscape" if _is_wide_sheet(root, has_drawing) else "portrait")
                if "paperSize" not in page_setup.attrib:
                    page_setup.set("paperSize", "9")  # A4

                data = etree.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(info.filename, data)

    return out_xlsx
