"""Hybrid PyMuPDF vector + image + table content extraction into DocumentIR."""

from __future__ import annotations

import re
from typing import Any

from .layout_analyzer import RawPageLayout
from .schema import BandIR, BlockIR, DocumentIR, LineIR, PageIR, SpanIR, TableCellIR, TableIR

_SYMBOL_BULLET_MAP = {
    "\uf0a7": "▪",  # Wingdings square
    "\uf0b7": "•",  # Symbol round
    "\uf076": "❖",  # Wingdings diamond
    "\uf0d8": "➢",  # Wingdings arrow
    "\uf0fc": "✓",  # Wingdings checkmark
}

_WINGDINGS_ASCII_MAP = {
    "§": "▪",
    "n": "▪",
    "l": "▪",
    "q": "▪",
    "v": "❖",
    "ü": "✓",
}

_BULLET_START_RE = re.compile(r"^\s*([•○▪❖➢✓\-–—*]|\d+[.)]|\[\d+\])\s+")
_EQ_NUM_RE = re.compile(r"^(.*?)\s*\((\d+[a-zA-Z]?)\)\s*$")
_WATERMARK_RE = re.compile(r"\bINTERNAL\b")
_CAPTION_RE = re.compile(r"^\s*(fig(?:ure|\.)|gambar|table|tabel)\b", re.IGNORECASE)


def _int_color_to_rgb(val: Any) -> tuple[int, int, int] | None:
    if val is None:
        return None
    if isinstance(val, (tuple, list)) and len(val) == 3:
        return tuple(max(0, min(255, int(round(c * 255 if max(val) <= 1.0 else c)))) for c in val)
    if isinstance(val, int):
        return ((val >> 16) & 0xFF, (val >> 8) & 0xFF, val & 0xFF)
    return None


def _rgb_to_hex(rgb: tuple[int, int, int] | None) -> str | None:
    if rgb is None:
        return None
    return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _map_pdf_font(pdf_font_name: str, flags: int = 0) -> tuple[str, bool, bool, bool]:
    """Map PDF font names to native Windows system fonts + style flags."""
    raw = (pdf_font_name or "").strip()
    if "+" in raw and len(raw.split("+", 1)[0]) == 6:
        raw = raw.split("+", 1)[1]
    low = raw.lower()

    is_bold = bool(flags & 16) or any(tok in low for tok in ("bold", "black", "heavy", "semibold", "demi"))
    is_italic = bool(flags & 2) or any(tok in low for tok in ("italic", "oblique"))
    is_mono = bool(flags & 8) or any(tok in low for tok in ("courier", "consolas", "mono", "menlo", "inconsolata", "nimbusmon"))

    if is_mono:
        family = "Courier New" if ("courier" in low or "nimbusmon" in low) else "Consolas"
    elif "calibri" in low or "carlito" in low:
        family = "Calibri"
    elif "cambria" in low or "caladea" in low:
        family = "Cambria"
    elif "segoe" in low:
        family = "Segoe UI"
    elif any(tok in low for tok in ("times", "nimbusrom", "cmr", "georgia", "garamond", "palatino", "serif", "lmroman")):
        family = "Times New Roman"
    elif any(tok in low for tok in ("helvetica", "arial", "nimbussan", "roboto", "sans", "inter", "verdana", "tahoma")):
        family = "Arial"
    elif "dejavu" in low:
        family = "DejaVu Sans"
    elif "noto" in low:
        family = "Noto Sans"
    else:
        # Clean suffix fallback
        base = re.sub(r"[-,](Bold|Italic|Oblique|Regular|Medium|Light|SemiBold|BoldItalic|MT|PS|PSMT).*$", "", raw, flags=re.IGNORECASE)
        family = base.strip() or "Times New Roman"

    return family, is_bold, is_italic, is_mono


def _normalize_line_spans(raw_spans: list[dict[str, Any]]) -> list[SpanIR]:
    """Convert raw PyMuPDF/pymupdf4llm spans into SpanIR with bullet and space fixes."""
    if not raw_spans:
        return []

    sizes = [float(s.get("size") or 10.0) for s in raw_spans if (s.get("text") or "").strip()]
    median_size = sorted(sizes)[len(sizes) // 2] if sizes else 10.0
    origins_y = [
        float(s["origin"][1])
        for s in raw_spans
        if s.get("origin") and (s.get("text") or "").strip() and float(s.get("size") or 10.0) >= median_size * 0.9
    ]
    baseline_y = sorted(origins_y)[len(origins_y) // 2] if origins_y else None

    out: list[SpanIR] = []
    non_empty_indices = [i for i, s in enumerate(raw_spans) if (s.get("text") or "").strip()]
    first_ne = non_empty_indices[0] if non_empty_indices else -1
    last_ne = non_empty_indices[-1] if non_empty_indices else -1

    for idx, sp in enumerate(raw_spans):
        text = sp.get("text") or ""
        if not text:
            continue
        # Preserve internal whitespace-only spans between non-empty spans (justified text fix!)
        if not text.strip():
            if first_ne < idx < last_ne:
                text = " "
            else:
                continue

        raw_font = sp.get("font") or ""
        font_low = raw_font.lower()
        flags = int(sp.get("flags") or 0)
        size = float(sp.get("size") or median_size)
        color = _int_color_to_rgb(sp.get("color"))
        mapped_font, bold, italic, mono = _map_pdf_font(raw_font, flags)

        # Font-aware bullet normalization at start of line
        stripped = text.strip()
        converted_bullet = False
        if idx == first_ne:
            # Find next non-empty raw span
            nxt = next((raw_spans[j] for j in range(idx + 1, len(raw_spans)) if (raw_spans[j].get("text") or "").strip()), None)
            nxt_font = (nxt.get("font") or "") if nxt else ""
            nxt_mapped = _map_pdf_font(nxt_font, int(nxt.get("flags") or 0))[0] if nxt else "Times New Roman"

            if stripped == "o" and "courier" in font_low and nxt is not None and "courier" not in nxt_font.lower():
                leading = text[: len(text) - len(text.lstrip())]
                trailing = text[len(text.rstrip()) :]
                text = f"{leading}○{trailing}"
                mapped_font = nxt_mapped
                mono = False
                converted_bullet = True
            elif "wingdings" in font_low and stripped in _WINGDINGS_ASCII_MAP:
                leading = text[: len(text) - len(text.lstrip())]
                trailing = text[len(text.rstrip()) :]
                text = f"{leading}{_WINGDINGS_ASCII_MAP[stripped]}{trailing}"
                mapped_font = nxt_mapped if "wingdings" not in nxt_font.lower() else "Arial"
                converted_bullet = True
            elif "symbol" in font_low and stripped == "·":
                leading = text[: len(text) - len(text.lstrip())]
                trailing = text[len(text.rstrip()) :]
                text = f"{leading}•{trailing}"
                mapped_font = nxt_mapped if "symbol" not in nxt_font.lower() else "Arial"
                converted_bullet = True

        # Private-use Unicode bullet mapping
        for bad, good in _SYMBOL_BULLET_MAP.items():
            if bad in text:
                text = text.replace(bad, good)
                converted_bullet = True
        if idx == first_ne and stripped == "§":
            text = text.replace("§", "▪")
            converted_bullet = True

        # Ensure separator space after converted bullet when next span has no leading space
        if converted_bullet and not text.endswith((" ", "\t")):
            nxt_any = next((raw_spans[j] for j in range(idx + 1, len(raw_spans)) if raw_spans[j].get("text")), None)
            if nxt_any and not (nxt_any.get("text") or "").startswith((" ", "\t")):
                text = text + "  "

        # Superscript / subscript detection
        is_sup = bool(flags & 1)
        is_sub = False
        if not is_sup and baseline_y is not None and size < median_size * 0.86 and sp.get("origin"):
            dy = baseline_y - float(sp["origin"][1])
            if dy > 1.5:
                is_sup = True
            elif dy < -1.2:
                is_sub = True

        # Replace bullet-space gap only when Courier 'o' was immediately followed by text with no space
        if idx == first_ne and out == [] and text.startswith("○") and len(text) > 1 and text[1] not in {" ", "\t"}:
            text = "○  " + text[1:]

        out.append(
            SpanIR(
                text=text,
                font=mapped_font,
                size=round(size, 1),
                color=color,
                bold=bold,
                italic=italic,
                superscript=is_sup,
                subscript=is_sub,
                monospace=mono,
            )
        )

    # Restore space between adjacent spans if raw bbox gap warrants one (handles justified gaps)
    # Build aligned raw spans list only when lengths match (fast path)
    return _merge_adjacent_spans(out)


def _merge_adjacent_spans(spans: list[SpanIR]) -> list[SpanIR]:
    if len(spans) <= 1:
        return spans
    merged: list[SpanIR] = [spans[0]]
    for sp in spans[1:]:
        prev = merged[-1]
        if (
            prev.font == sp.font
            and prev.size == sp.size
            and prev.color == sp.color
            and prev.bold == sp.bold
            and prev.italic == sp.italic
            and prev.superscript == sp.superscript
            and prev.subscript == sp.subscript
            and prev.monospace == sp.monospace
        ):
            merged[-1] = SpanIR(
                text=prev.text + sp.text,
                font=prev.font,
                size=prev.size,
                color=prev.color,
                bold=prev.bold,
                italic=prev.italic,
                superscript=prev.superscript,
                subscript=prev.subscript,
                monospace=prev.monospace,
            )
        else:
            merged.append(sp)
    return merged


def _inject_bbox_spaces(raw_spans: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Insert space span between consecutive non-whitespace spans separated by a visible horizontal gap."""
    if len(raw_spans) <= 1:
        return raw_spans
    out: list[dict[str, Any]] = []
    for i, sp in enumerate(raw_spans):
        if i > 0 and out:
            prev = out[-1]
            ptxt = prev.get("text") or ""
            ctxt = sp.get("text") or ""
            pb = prev.get("bbox")
            cb = sp.get("bbox")
            if pb and cb and ptxt.strip() and ctxt.strip() and not ptxt.endswith(" ") and not ctxt.startswith(" "):
                gap = float(cb[0]) - float(pb[2])
                sz = min(float(prev.get("size") or 10.0), float(sp.get("size") or 10.0))
                if gap > max(1.2, sz * 0.16):
                    out.append({**prev, "text": " "})
        out.append(sp)
    return out


def _extract_lines_from_box(box: dict[str, Any], page, is_scanned: bool) -> list[LineIR]:
    import pymupdf

    lines: list[LineIR] = []
    raw_lines = box.get("textlines") or []

    # On digital pages, skip rotated/diagonal watermark text via page.get_text("dict") if needed
    if not raw_lines and not is_scanned:
        rect = pymupdf.Rect(box["x0"], box["y0"], box["x1"], box["y1"]) & page.rect
        if not rect.is_empty:
            tdict = page.get_text("dict", clip=rect)
            for blk in tdict.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for ln in blk.get("lines", []):
                    d = ln.get("dir", (1.0, 0.0))
                    if abs(d[1]) > 0.25:
                        continue
                    raw_lines.append(ln)

    for ln in raw_lines:
        lb = ln.get("bbox") or (box["x0"], box["y0"], box["x1"], box["y1"])
        d = ln.get("dir")
        if d is not None and abs(d[1]) > 0.25:
            continue
        raw_spans = _inject_bbox_spaces(list(ln.get("spans") or []))
        spans = _normalize_line_spans(raw_spans)
        if not spans:
            continue
        full_txt = "".join(s.text for s in spans).strip()
        if not full_txt:
            continue
        lines.append(LineIR(bbox=(float(lb[0]), float(lb[1]), float(lb[2]), float(lb[3])), spans=spans))

    return lines


def _line_text(ln: LineIR) -> str:
    return "".join(s.text for s in ln.spans)


def _detect_alignment(
    lines: list[LineIR],
    col_x0: float,
    col_x1: float,
    boxclass: str,
) -> str:
    if not lines:
        return "left"
    col_w = max(10.0, col_x1 - col_x0)
    if boxclass == "formula":
        return "center"

    if len(lines) == 1:
        ln = lines[0]
        lgap = ln.bbox[0] - col_x0
        rgap = col_x1 - ln.bbox[2]
        lw = ln.bbox[2] - ln.bbox[0]
        if lw < col_w * 0.85 and lgap > 14.0 and rgap > 14.0 and abs(lgap - rgap) <= 16.0:
            return "center"
        if lgap > 32.0 and rgap < 10.0 and lw < col_w * 0.72:
            return "right"
        return "left"

    # Multi-line checks
    non_last = lines[:-1]
    centered_votes = 0
    justified_votes = 0
    for ln in lines:
        lgap = ln.bbox[0] - col_x0
        rgap = col_x1 - ln.bbox[2]
        lw = ln.bbox[2] - ln.bbox[0]
        if lw < col_w * 0.90 and lgap > 12.0 and rgap > 12.0 and abs(lgap - rgap) <= 16.0:
            centered_votes += 1
    if centered_votes == len(lines):
        return "center"

    for ln in non_last:
        lgap = ln.bbox[0] - col_x0
        rgap = col_x1 - ln.bbox[2]
        if lgap <= 28.0 and rgap <= 9.0:
            justified_votes += 1
    if len(non_last) >= 1 and justified_votes / len(non_last) >= 0.70 and col_w >= 140.0:
        return "justify"

    return "left"


def _compute_indents(lines: list[LineIR], col_x0: float, align: str, kind: str) -> tuple[float, float]:
    """Return (left_indent_pt, first_line_indent_pt)."""
    if not lines or align in {"center", "right"}:
        return 0.0, 0.0
    first_x0 = lines[0].bbox[0]
    if len(lines) == 1:
        left_pt = max(0.0, first_x0 - col_x0)
        return (round(left_pt, 1) if left_pt >= 6.0 else 0.0), 0.0

    rest_x0 = min(ln.bbox[0] for ln in lines[1:])
    diff = first_x0 - rest_x0
    if abs(diff) <= 3.0:
        left_pt = max(0.0, min(first_x0, rest_x0) - col_x0)
        return (round(left_pt, 1) if left_pt >= 6.0 else 0.0), 0.0

    if diff < -3.0:
        # Hanging indent (bullets, [1] references, definition lists)
        left_pt = max(0.0, rest_x0 - col_x0)
        hang_pt = max(-42.0, diff)
        return round(left_pt, 1), round(hang_pt, 1)

    # First-line indent (academic paragraph start)
    left_pt = max(0.0, rest_x0 - col_x0)
    first_pt = min(36.0, diff)
    return (round(left_pt, 1) if left_pt >= 6.0 else 0.0), round(first_pt, 1)


def _mark_hard_breaks(lines: list[LineIR], col_x1: float, kind: str) -> None:
    if len(lines) <= 1 or kind == "list_item":
        return
    for i in range(len(lines) - 1):
        cur = lines[i]
        nxt = lines[i + 1]
        cur_txt = _line_text(cur).strip()
        nxt_txt = _line_text(nxt).strip()
        cur_h = max(8.0, cur.bbox[3] - cur.bbox[1])
        vgap = nxt.bbox[1] - cur.bbox[3]

        # Key-value / address / explicit line gap
        if vgap > cur_h * 0.85:
            cur.hard_break_after = True
        elif cur.bbox[2] < col_x1 - 45.0 and (
            cur_txt.endswith(":")
            or (nxt_txt and re.match(r"^(Nama|NIM|Kelas|Judul|Email|Jl\.|Program|Fakultas|Universitas)\b", nxt_txt))
        ):
            cur.hard_break_after = True


def _build_text_block(
    box: dict[str, Any],
    page,
    col_x0: float,
    col_x1: float,
    is_scanned: bool,
) -> BlockIR | None:
    cls = box.get("boxclass", "text")
    lines = _extract_lines_from_box(box, page, is_scanned=is_scanned)
    if not lines:
        return None

    full_text = " ".join(_line_text(ln).strip() for ln in lines).strip()
    if not full_text:
        return None

    # Map layout class -> IR kind
    if cls == "title":
        kind = "heading"
        header_level = 1
    elif cls == "section-header":
        # Reclassify bulleted bold labels like "• Data:" as list items so they don't bloat outline
        if _BULLET_START_RE.match(full_text):
            kind = "list_item"
            header_level = 0
        else:
            kind = "heading"
            header_level = int(box.get("header_level") or 2)
    elif cls == "list-item":
        kind = "list_item"
        header_level = 0
    elif cls == "caption":
        kind = "caption"
        header_level = 0
    elif cls == "formula":
        kind = "formula"
        header_level = 0
    elif cls == "footnote":
        kind = "footnote"
        header_level = 0
    elif cls == "page-header":
        kind = "header"
        header_level = 0
    elif cls == "page-footer":
        kind = "footer"
        header_level = 0
    else:
        kind = "paragraph"
        header_level = 0

    # Detect equation number on formulas like "... (2)"
    eq_number: str | None = None
    if kind == "formula":
        m = _EQ_NUM_RE.match(full_text)
        if m and m.group(1).strip():
            eq_number = f"({m.group(2)})"
            # Trim trailing "(N)" from last span
            last_ln = lines[-1]
            tail_re = re.compile(r"\s*\(" + re.escape(m.group(2)) + r"\)\s*$")
            for sp_i in range(len(last_ln.spans) - 1, -1, -1):
                new_t = tail_re.sub("", last_ln.spans[sp_i].text)
                if new_t != last_ln.spans[sp_i].text:
                    last_ln.spans[sp_i].text = new_t
                    break

    align = _detect_alignment(lines, col_x0, col_x1, cls)
    if kind == "caption" and _CAPTION_RE.match(full_text) and len(lines) <= 2:
        # Preserve centered captions (like IEEE TABEL I) if centered in column
        pass
    left_indent, first_indent = _compute_indents(lines, col_x0, align, kind)
    _mark_hard_breaks(lines, col_x1, kind)

    bbox = (float(box["x0"]), float(box["y0"]), float(box["x1"]), float(box["y1"]))
    return BlockIR(
        kind=kind,
        bbox=bbox,
        header_level=header_level,
        lines=lines,
        align=align,
        left_indent_pt=left_indent,
        first_line_indent_pt=first_indent,
        keep_with_next=(kind == "heading"),
        eq_number=eq_number,
    )


def _build_picture_block(box: dict[str, Any], page, dpi: int = 220) -> BlockIR | None:
    import pymupdf

    rect = pymupdf.Rect(float(box["x0"]) - 1.5, float(box["y0"]) - 1.5, float(box["x1"]) + 1.5, float(box["y1"]) + 1.5)
    rect = rect & page.rect
    if rect.is_empty or rect.width < 10.0 or rect.height < 10.0:
        return None

    pix = page.get_pixmap(clip=rect, dpi=dpi, alpha=False)
    return BlockIR(
        kind="picture",
        bbox=(rect.x0, rect.y0, rect.x1, rect.y1),
        align="center",
        image_bytes=pix.tobytes("png"),
        image_width_pt=rect.width,
        image_height_pt=rect.height,
        space_before_pt=3.0,
        space_after_pt=3.0,
    )


def _sample_cell_bg_hex(drawings: list[dict[str, Any]], cell_bbox: tuple[float, float, float, float]) -> str | None:
    """Return fill hex color if a solid drawing rect covers most of cell_bbox."""
    cx0, cy0, cx1, cy1 = cell_bbox
    c_area = max(1.0, (cx1 - cx0) * (cy1 - cy0))
    for d in drawings:
        fill = d.get("fill")
        if fill is None:
            continue
        dr = d.get("rect")
        if dr is None:
            continue
        ix0 = max(cx0, float(dr[0]))
        iy0 = max(cy0, float(dr[1]))
        ix1 = min(cx1, float(dr[2]))
        iy1 = min(cy1, float(dr[3]))
        if ix1 <= ix0 or iy1 <= iy0:
            continue
        if (ix1 - ix0) * (iy1 - iy0) / c_area >= 0.60:
            rgb = _int_color_to_rgb(fill)
            # Ignore pure white fills
            if rgb is not None and rgb != (255, 255, 255):
                return _rgb_to_hex(rgb)
    return None


def _luminance(rgb: tuple[int, int, int]) -> float:
    return 0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]


def _extract_horizontal_cell_text(page, cell_bbox: tuple[float, float, float, float]) -> tuple[str, tuple[int, int, int] | None, bool, float | None]:
    """Extract horizontal-only text + style hint inside a table cell (ignores diagonal watermarks)."""
    import pymupdf

    rect = pymupdf.Rect(*cell_bbox) & page.rect
    if rect.is_empty:
        return "", None, False, None

    tdict = page.get_text("dict", clip=rect)
    line_texts: list[str] = []
    first_color: tuple[int, int, int] | None = None
    bold_chars = 0
    total_chars = 0
    sizes: list[float] = []

    for blk in tdict.get("blocks", []):
        if blk.get("type") != 0:
            continue
        for ln in blk.get("lines", []):
            d = ln.get("dir", (1.0, 0.0))
            if abs(d[1]) > 0.25:
                continue
            raw_spans = _inject_bbox_spaces(list(ln.get("spans") or []))
            parts: list[str] = []
            for sp in raw_spans:
                t = sp.get("text") or ""
                if not t:
                    continue
                if t.strip():
                    flags = int(sp.get("flags") or 0)
                    raw_f = (sp.get("font") or "").lower()
                    is_b = bool(flags & 16) or "bold" in raw_f
                    if is_b:
                        bold_chars += len(t.strip())
                    total_chars += len(t.strip())
                    if first_color is None:
                        first_color = _int_color_to_rgb(sp.get("color"))
                    sizes.append(float(sp.get("size") or 9.0))
                parts.append(t)
            joined = "".join(parts).strip()
            if joined:
                joined = _WATERMARK_RE.sub("", joined).strip()
                if joined:
                    line_texts.append(joined)

    text = "\n".join(line_texts).strip()
    is_bold = total_chars > 0 and (bold_chars / total_chars) >= 0.65
    avg_size = round(sorted(sizes)[len(sizes) // 2], 1) if sizes else None
    return text, first_color, is_bold, avg_size


def _intersect_ratio(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    x0 = max(a[0], b[0])
    y0 = max(a[1], b[1])
    x1 = min(a[2], b[2])
    y1 = min(a[3], b[3])
    if x1 <= x0 or y1 <= y0:
        return 0.0
    inter = (x1 - x0) * (y1 - y0)
    a_area = max(1.0, (a[2] - a[0]) * (a[3] - a[1]))
    b_area = max(1.0, (b[2] - b[0]) * (b[3] - b[1]))
    return inter / min(a_area, b_area)


def _grid_from_pymupdf_table(ft, page, drawings: list[dict[str, Any]]) -> TableIR | None:
    """Build TableIR from a PyMuPDF find_tables() result, preserving merges & cell fills."""
    rows_raw = ft.extract()
    if not rows_raw or len(rows_raw) < 2:
        return None
    n_rows = len(rows_raw)
    n_cols = max(len(r) for r in rows_raw)
    if n_cols < 2:
        return None

    # Check if data rows have broken None gaps (watermark split indicator)
    # Only flag suspicious when >= 2 cells in a single row are None while the row isn't a real header row
    none_gap_rows = 0
    for r_i, row in enumerate(rows_raw):
        if r_i == 0:
            continue
        if sum(1 for v in row if v is None) >= max(2, n_cols // 2):
            none_gap_rows += 1
    if none_gap_rows >= 1 and n_rows >= 4:
        # Let pdfplumber try first if watermark broke gridlines
        return None

    ft_rows = ft.rows
    col_x_edges: list[float] = []
    # Derive column widths from row with max distinct non-None bboxes
    best_row = max(ft_rows, key=lambda r: sum(1 for c in r.cells if c is not None))
    valid_cells = [c for c in best_row.cells if c is not None]
    if valid_cells:
        sorted_vc = sorted(valid_cells, key=lambda c: c[0])
        col_widths = [max(16.0, float(c[2]) - float(c[0])) for c in sorted_vc]
        if len(col_widths) < n_cols:
            avg = sum(col_widths) / len(col_widths)
            col_widths.extend([avg] * (n_cols - len(col_widths)))
    else:
        bx0, _, bx1, _ = ft.bbox
        col_widths = [(bx1 - bx0) / n_cols] * n_cols

    # Deduplicate merged cell bboxes into (row, col, rowspan, colspan)
    bbox_origin: dict[tuple[int, int, int, int], tuple[int, int]] = {}
    span_map: dict[tuple[int, int], tuple[int, int]] = {}
    cell_bbox_map: dict[tuple[int, int], tuple[float, float, float, float]] = {}

    for r_i, ft_row in enumerate(ft_rows):
        for c_i, cb in enumerate(ft_row.cells):
            if cb is None:
                continue
            key = tuple(int(round(v)) for v in cb)
            if key in bbox_origin:
                orow, ocol = bbox_origin[key]
                rs, cs = span_map[(orow, ocol)]
                span_map[(orow, ocol)] = (max(rs, r_i - orow + 1), max(cs, c_i - ocol + 1))
            else:
                bbox_origin[key] = (r_i, c_i)
                span_map[(r_i, c_i)] = (1, 1)
                cell_bbox_map[(r_i, c_i)] = (float(cb[0]), float(cb[1]), float(cb[2]), float(cb[3]))

    # Note: PyMuPDF leaves merged continuation cells as None; infer spans from raw bbox edges
    if len(col_widths) == n_cols:
        tbl_x0 = float(ft.bbox[0])
        col_x_edges = [tbl_x0]
        for w in col_widths:
            col_x_edges.append(col_x_edges[-1] + w)
        for (r_i, c_i), cb in list(cell_bbox_map.items()):
            rs, cs = span_map[(r_i, c_i)]
            # Horizontal span
            end_c = c_i
            for k in range(c_i + 1, n_cols):
                mid = (col_x_edges[k] + col_x_edges[k + 1]) * 0.5
                if cb[0] <= mid <= cb[2]:
                    end_c = k
            cs = max(cs, end_c - c_i + 1)
            span_map[(r_i, c_i)] = (rs, cs)

    cells: list[TableCellIR] = []
    for (r_i, c_i), cb in sorted(cell_bbox_map.items()):
        rs, cs = span_map[(r_i, c_i)]
        txt, fg_rgb, is_bold, fsize = _extract_horizontal_cell_text(page, cb)
        bg_hex = _sample_cell_bg_hex(drawings, cb)
        # Ensure readable text on dark shaded headers
        if bg_hex and fg_rgb is not None:
            bg_rgb = (int(bg_hex[0:2], 16), int(bg_hex[2:4], 16), int(bg_hex[4:6], 16))
            if _luminance(bg_rgb) < 110 and _luminance(fg_rgb) < 110:
                fg_rgb = (255, 255, 255)
        cells.append(
            TableCellIR(
                text=txt,
                row=r_i,
                col=c_i,
                rowspan=rs,
                colspan=cs,
                bg_hex=bg_hex,
                text_color=fg_rgb,
                bold=is_bold or (r_i == 0 and bool(bg_hex)),
                font_size=fsize,
                align="center" if (r_i == 0 and cs > 1) else "left",
            )
        )

    # Drop completely empty ghost columns (artifact of merged header line splitting)
    non_empty_cols = sorted({c.col for c in cells if c.text.strip()})
    if 0 < len(non_empty_cols) < n_cols:
        # Only compact when removed columns have no text in any single-column cell
        col_has_text = {c_i: False for c_i in range(n_cols)}
        for c in cells:
            if c.text.strip():
                for k in range(c.col, min(n_cols, c.col + c.colspan)):
                    col_has_text[k] = True
        keep_cols = [c_i for c_i in range(n_cols) if col_has_text[c_i]]
        if 1 < len(keep_cols) < n_cols:
            remap = {old_c: new_c for new_c, old_c in enumerate(keep_cols)}
            new_cells: list[TableCellIR] = []
            for c in cells:
                kept_span = [remap[k] for k in range(c.col, min(n_cols, c.col + c.colspan)) if k in remap]
                if not kept_span:
                    continue
                c.col = kept_span[0]
                c.colspan = kept_span[-1] - kept_span[0] + 1
                new_cells.append(c)
            cells = new_cells
            col_widths = [col_widths[c_i] for c_i in keep_cols]
            n_cols = len(keep_cols)

    header_rows = 2 if (n_rows > 2 and any(c.row == 0 and c.colspan > 1 for c in cells)) else 1
    return TableIR(
        rows=n_rows,
        cols=n_cols,
        cells=cells,
        col_widths_pt=col_widths,
        has_borders=True,
        header_rows=header_rows,
    )


def _grid_from_pdfplumber(page_idx: int, pdf_path: str, rect_tuple: tuple[float, float, float, float], drawings: list[dict[str, Any]]) -> TableIR | None:
    try:
        import pdfplumber
    except ImportError:
        return None

    try:
        with pdfplumber.open(pdf_path) as pdf:
            pl_page = pdf.pages[page_idx]
            cropped = pl_page.crop(rect_tuple)
            found = cropped.find_tables()
            if not found:
                return None
            tbl = max(found, key=lambda t: len(t.extract() or []))
            raw = tbl.extract()
            if not raw or len(raw) < 2:
                return None
            n_rows = len(raw)
            n_cols = max(len(r) for r in raw)
            if n_cols < 2:
                return None

            bx0, _, bx1, _ = tbl.bbox
            col_widths = [(bx1 - bx0) / n_cols] * n_cols
            cells: list[TableCellIR] = []
            for r_i, row in enumerate(raw):
                trow = tbl.rows[r_i] if r_i < len(tbl.rows) else None
                for c_i in range(n_cols):
                    val = row[c_i] if c_i < len(row) else None
                    if val is None:
                        continue
                    txt = _WATERMARK_RE.sub("", str(val)).strip()
                    cb = trow.cells[c_i] if (trow and c_i < len(trow.cells) and trow.cells[c_i]) else None
                    bg_hex = _sample_cell_bg_hex(drawings, cb) if cb else None
                    fg = (255, 255, 255) if (bg_hex and _luminance((int(bg_hex[0:2], 16), int(bg_hex[2:4], 16), int(bg_hex[4:6], 16))) < 110) else None
                    cells.append(
                        TableCellIR(
                            text=txt,
                            row=r_i,
                            col=c_i,
                            bg_hex=bg_hex,
                            text_color=fg,
                            bold=(r_i == 0),
                            font_size=8.0 if n_cols >= 8 else 8.5,
                        )
                    )
            return TableIR(
                rows=n_rows,
                cols=n_cols,
                cells=cells,
                col_widths_pt=col_widths,
                has_borders=True,
                header_rows=1,
            )
    except Exception:
        return None


def _grid_from_ml_table(box: dict[str, Any], drawings: list[dict[str, Any]]) -> TableIR | None:
    tbl_data = box.get("table")
    if not tbl_data:
        return None
    extract = tbl_data.get("extract")
    if not extract or not isinstance(extract, list):
        return None
    n_rows = len(extract)
    n_cols = max((len(r) for r in extract if isinstance(r, list)), default=0)
    if n_rows < 1 or n_cols < 1:
        return None

    x0, y0, x1, y1 = float(box["x0"]), float(box["y0"]), float(box["x1"]), float(box["y1"])
    w = max(20.0, x1 - x0)
    col_widths = [w / n_cols] * n_cols
    ml_cells = tbl_data.get("cells") or []

    # Merge mid-word split cells in row 0 (e.g. ['Skenari', 'o kedatan', 'gan per jam punca', 'k'])
    if n_rows >= 2 and n_cols >= 3:
        r0_vals = [str(extract[0][c] or "").strip() if (isinstance(extract[0], list) and c < len(extract[0])) else "" for c in range(n_cols)]
        # Build list of (start_col, colspan, text)
        groups: list[tuple[int, int, str]] = []
        c = 0
        while c < n_cols:
            if not r0_vals[c]:
                groups.append((c, 1, ""))
                c += 1
                continue
            start_c = c
            acc = r0_vals[c]
            while c + 1 < n_cols and r0_vals[c + 1]:
                prev_end = acc[-1]
                nxt_start = r0_vals[c + 1][0]
                if prev_end.islower() and nxt_start.islower():
                    # Clearly a single word sliced across column boundaries
                    acc = acc + r0_vals[c + 1]
                    c += 1
                else:
                    break
            groups.append((start_c, c - start_c + 1, acc))
            c += 1
        r0_merged_map = {sc: (cs, txt) for sc, cs, txt in groups}
    else:
        r0_merged_map = None

    cells: list[TableCellIR] = []
    for r_i, row in enumerate(extract):
        if r_i == 0 and r0_merged_map is not None and any(cs > 1 for cs, _ in r0_merged_map.values()):
            for c_i in sorted(r0_merged_map.keys()):
                cs, txt = r0_merged_map[c_i]
                txt = _WATERMARK_RE.sub("", txt.replace("<br>", "\n")).strip()
                bg_hex = None
                if 0 < len(ml_cells) and c_i < len(ml_cells[0]) and ml_cells[0][c_i]:
                    cb = ml_cells[0][c_i]
                    if isinstance(cb, (list, tuple)) and len(cb) == 4:
                        bg_hex = _sample_cell_bg_hex(drawings, tuple(float(v) for v in cb))
                fg = (255, 255, 255) if (bg_hex and _luminance((int(bg_hex[0:2], 16), int(bg_hex[2:4], 16), int(bg_hex[4:6], 16))) < 110) else None
                cells.append(
                    TableCellIR(
                        text=txt,
                        row=0,
                        col=c_i,
                        colspan=cs,
                        bg_hex=bg_hex,
                        text_color=fg,
                        bold=True,
                        align="center" if cs > 1 else "left",
                        font_size=8.0 if n_cols >= 7 else 8.5,
                    )
                )
            continue
        for c_i in range(n_cols):
            raw_val = row[c_i] if (isinstance(row, list) and c_i < len(row)) else ""
            if raw_val is None:
                continue
            txt = _WATERMARK_RE.sub("", str(raw_val).replace("<br>", "\n")).strip()
            bg_hex = None
            if r_i < len(ml_cells) and c_i < len(ml_cells[r_i]) and ml_cells[r_i][c_i]:
                cb = ml_cells[r_i][c_i]
                if isinstance(cb, (list, tuple)) and len(cb) == 4:
                    bg_hex = _sample_cell_bg_hex(drawings, tuple(float(v) for v in cb))
            fg = (255, 255, 255) if (bg_hex and _luminance((int(bg_hex[0:2], 16), int(bg_hex[2:4], 16), int(bg_hex[4:6], 16))) < 110) else None
            cells.append(
                TableCellIR(
                    text=txt,
                    row=r_i,
                    col=c_i,
                    bg_hex=bg_hex,
                    text_color=fg,
                    bold=(r_i == 0),
                    font_size=8.0 if n_cols >= 7 else 8.5,
                )
            )

    return TableIR(
        rows=n_rows,
        cols=n_cols,
        cells=cells,
        col_widths_pt=col_widths,
        has_borders=True,
        header_rows=1,
    )


def _build_table_block(
    box: dict[str, Any],
    page,
    page_idx: int,
    pdf_path: str | None,
    drawings: list[dict[str, Any]],
    is_scanned: bool,
) -> BlockIR | None:
    import pymupdf

    rect = pymupdf.Rect(float(box["x0"]) - 3.0, float(box["y0"]) - 3.0, float(box["x1"]) + 3.0, float(box["y1"]) + 3.0) & page.rect
    rect_tuple = (rect.x0, rect.y0, rect.x1, rect.y1)
    table_ir: TableIR | None = None
    ml_rows = int((box.get("table") or {}).get("row_count") or 0)
    ml_cols = int((box.get("table") or {}).get("col_count") or 0)

    # 1. Digital pages: try PyMuPDF strict ruled table extractor first,
    #    STRICTLY filtered by bbox overlap (find_tables returns all page tables with empty clipped ones!).
    if not is_scanned and not rect.is_empty:
        try:
            ft_res = page.find_tables(clip=rect, strategy="lines_strict")
            matching = [
                t for t in ft_res.tables
                if _intersect_ratio(tuple(float(v) for v in t.bbox), rect_tuple) >= 0.65
                and any(any((c or "").strip() for c in row) for row in (t.extract() or []))
            ]
            if matching:
                best_ft = max(matching, key=lambda t: _intersect_ratio(tuple(float(v) for v in t.bbox), rect_tuple))
                cand = _grid_from_pymupdf_table(best_ft, page, drawings)
                # Reject PyMuPDF over-segmentation (9 ghost cols vs 5) or missing header/edge cols
                if cand is not None and (
                    (ml_cols <= 0 or (ml_cols <= cand.cols <= ml_cols + 1))
                    and (ml_rows <= 0 or cand.rows >= ml_rows)
                ):
                    table_ir = cand
        except Exception:
            table_ir = None

        # 2. If watermark/gridline break caused PyMuPDF to bail, try pdfplumber
        if table_ir is None and pdf_path:
            pl_cand = _grid_from_pdfplumber(page_idx, pdf_path, rect_tuple, drawings)
            if pl_cand is not None and (ml_rows <= 0 or pl_cand.rows >= ml_rows) and (ml_cols <= 0 or pl_cand.cols >= ml_cols):
                table_ir = pl_cand

    # 3. Fallback (or borderless tables / scanned pages / merged-header tables): use ML TableGridExtractor V4 result
    if table_ir is None:
        table_ir = _grid_from_ml_table(box, drawings)

    if table_ir is None:
        return None

    return BlockIR(
        kind="table",
        bbox=(float(box["x0"]), float(box["y0"]), float(box["x1"]), float(box["y1"])),
        table=table_ir,
        space_before_pt=3.0,
        space_after_pt=5.0,
    )


def _extract_block_list(
    raw_boxes: list[dict[str, Any]],
    page,
    page_idx: int,
    pdf_path: str | None,
    col_x0: float,
    col_x1: float,
    drawings: list[dict[str, Any]],
    is_scanned: bool,
) -> list[BlockIR]:
    blocks: list[BlockIR] = []
    for box in raw_boxes:
        cls = box.get("boxclass", "text")
        if cls == "picture":
            blk = _build_picture_block(box, page)
        elif cls == "table":
            blk = _build_table_block(box, page, page_idx, pdf_path, drawings, is_scanned)
        else:
            blk = _build_text_block(box, page, col_x0, col_x1, is_scanned)
        if blk is not None:
            blocks.append(blk)

    # Set keep_with_next between pictures/tables and adjacent captions
    for i in range(len(blocks) - 1):
        cur, nxt = blocks[i], blocks[i + 1]
        if cur.kind == "picture" and nxt.kind == "caption":
            cur.keep_with_next = True
        elif cur.kind == "caption" and nxt.kind in {"table", "picture"}:
            cur.keep_with_next = True
        elif cur.kind == "table" and nxt.kind == "caption":
            # Keep caption below table slightly close
            nxt.space_before_pt = 2.0

    # Derive natural space_before / space_after from vertical gaps
    for i in range(len(blocks)):
        b = blocks[i]
        if b.kind == "heading":
            b.space_before_pt = 4.0 if i > 0 else 0.0
            b.space_after_pt = 1.5
        elif b.kind == "formula":
            b.space_before_pt = 1.5
            b.space_after_pt = 1.5
        elif b.kind == "caption":
            b.space_before_pt = 1.5
            b.space_after_pt = 1.5
        elif b.kind == "list_item":
            b.space_before_pt = 0.0
            b.space_after_pt = 1.2
        elif b.kind == "paragraph":
            if i > 0:
                gap = max(0.0, b.bbox[1] - blocks[i - 1].bbox[3])
                b.space_before_pt = round(min(6.0, max(0.0, gap * 0.28)), 1)
            b.space_after_pt = 1.5

    return blocks


def extract_document(doc, raw_pages: list[RawPageLayout], pdf_path: str | None = None) -> DocumentIR:
    """Convert raw ONNX layout pages into a rich DocumentIR ready for DOCX compilation."""
    ir_pages: list[PageIR] = []

    for rp in raw_pages:
        page = doc[rp.page_num]
        drawings = page.get_drawings() if not rp.is_scanned else []

        # Compute page margins from body content bounds (clamped cleanly)
        body_x0s: list[float] = []
        body_x1s: list[float] = []
        body_y0s: list[float] = []
        body_y1s: list[float] = []
        for band in rp.bands:
            for b in band.left_boxes + band.right_boxes:
                body_x0s.append(float(b["x0"]))
                body_x1s.append(float(b["x1"]))
                body_y0s.append(float(b["y0"]))
                body_y1s.append(float(b["y1"]))

        ml = max(28.0, min(58.0, min(body_x0s))) if body_x0s else 42.0
        mr = max(28.0, min(58.0, rp.width_pt - max(body_x1s))) if body_x1s else 42.0
        mt = max(24.0, min(46.0, min(body_y0s))) if body_y0s else 36.0
        mb = max(24.0, min(46.0, rp.height_pt - max(body_y1s))) if body_y1s else 36.0
        # Keep symmetric margins when very close (looks cleaner in Word/LibreOffice)
        if abs(ml - mr) <= 10.0:
            sym = round((ml + mr) * 0.5, 1)
            ml = mr = sym

        headers = _extract_block_list(
            rp.headers, page, rp.page_num, pdf_path, ml, rp.width_pt - mr, drawings, rp.is_scanned
        )
        footers = _extract_block_list(
            rp.footers, page, rp.page_num, pdf_path, ml, rp.width_pt - mr, drawings, rp.is_scanned
        )

        bands: list[BandIR] = []
        for rb in rp.bands:
            if rb.columns == 2 and len(rb.col_bounds_pt) == 2:
                lx0, lx1 = rb.col_bounds_pt[0]
                rx0, rx1 = rb.col_bounds_pt[1]
                lblocks = _extract_block_list(
                    rb.left_boxes, page, rp.page_num, pdf_path, lx0, lx1, drawings, rp.is_scanned
                )
                rblocks = _extract_block_list(
                    rb.right_boxes, page, rp.page_num, pdf_path, rx0, rx1, drawings, rp.is_scanned
                )
                bands.append(
                    BandIR(
                        columns=2,
                        y0=rb.y0,
                        y1=rb.y1,
                        col_widths_pt=[max(80.0, lx1 - lx0), max(80.0, rx1 - rx0)],
                        col_bounds_pt=rb.col_bounds_pt,
                        gutter_pt=rb.gutter_pt,
                        left_blocks=lblocks,
                        right_blocks=rblocks,
                    )
                )
            else:
                fx0, fx1 = rb.col_bounds_pt[0] if rb.col_bounds_pt else (ml, rp.width_pt - mr)
                lblocks = _extract_block_list(
                    rb.left_boxes, page, rp.page_num, pdf_path, fx0, fx1, drawings, rp.is_scanned
                )
                bands.append(
                    BandIR(
                        columns=1,
                        y0=rb.y0,
                        y1=rb.y1,
                        col_widths_pt=[max(100.0, rp.width_pt - ml - mr)],
                        col_bounds_pt=[(fx0, fx1)],
                        left_blocks=lblocks,
                    )
                )

        ir_pages.append(
            PageIR(
                page_num=rp.page_num,
                width_pt=rp.width_pt,
                height_pt=rp.height_pt,
                margin_left_pt=round(ml, 1),
                margin_right_pt=round(mr, 1),
                margin_top_pt=round(mt, 1),
                margin_bottom_pt=round(mb, 1),
                headers=headers,
                footers=footers,
                bands=bands,
                is_scanned=rp.is_scanned,
            )
        )

    return DocumentIR(pages=ir_pages)
