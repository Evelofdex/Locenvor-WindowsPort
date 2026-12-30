"""ONNX layout analysis (pymupdf.layout) + visual recovery + multi-column band partitioning."""

from __future__ import annotations

import contextlib
import io
import json
import re
from dataclasses import dataclass, field
from typing import Any

from converters import common

_FIGURE_CAPTION_RE = re.compile(r"^\s*(fig(?:ure|\.)|gambar|chart|diagram)\b", re.IGNORECASE)


@dataclass
class RawBand:
    columns: int
    y0: float
    y1: float
    col_bounds_pt: list[tuple[float, float]] = field(default_factory=list)
    gutter_pt: float = 14.0
    left_boxes: list[dict[str, Any]] = field(default_factory=list)
    right_boxes: list[dict[str, Any]] = field(default_factory=list)


@dataclass
class RawPageLayout:
    page_num: int  # 0-based
    width_pt: float
    height_pt: float
    is_scanned: bool
    headers: list[dict[str, Any]] = field(default_factory=list)
    footers: list[dict[str, Any]] = field(default_factory=list)
    bands: list[RawBand] = field(default_factory=list)
    all_boxes: list[dict[str, Any]] = field(default_factory=list)


def _rect_area(r: tuple[float, float, float, float]) -> float:
    return max(0.0, r[2] - r[0]) * max(0.0, r[3] - r[1])


def _intersect_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    x0 = max(a[0], b[0])
    y0 = max(a[1], b[1])
    x1 = min(a[2], b[2])
    y1 = min(a[3], b[3])
    if x1 <= x0 or y1 <= y0:
        return 0.0
    return (x1 - x0) * (y1 - y0)


def _box_rect(box: dict[str, Any]) -> tuple[float, float, float, float]:
    return (float(box["x0"]), float(box["y0"]), float(box["x1"]), float(box["y1"]))


def _box_text_preview(box: dict[str, Any]) -> str:
    parts: list[str] = []
    for ln in box.get("textlines") or []:
        for sp in ln.get("spans") or []:
            t = sp.get("text")
            if t:
                parts.append(t)
    return " ".join(parts).strip()


def _is_empty_side_artifact(box: dict[str, Any], page_w: float) -> bool:
    cls = box.get("boxclass", "")
    x0, y0, x1, y1 = _box_rect(box)
    w = x1 - x0
    h = y1 - y0
    txt = _box_text_preview(box)
    if cls in {"page-header", "page-footer"} and not txt:
        return True
    if cls == "page-header" and (x0 > page_w * 0.90 or x1 < page_w * 0.08) and w < 25.0 and h > w * 2:
        return True
    return False


def _has_nearby_figure_caption(rect: tuple[float, float, float, float], boxes: list[dict[str, Any]]) -> bool:
    rx0, ry0, rx1, ry1 = rect
    for b in boxes:
        cls = b.get("boxclass", "")
        if cls not in {"caption", "text"}:
            continue
        bx0, by0, bx1, by1 = _box_rect(b)
        h_overlap = min(rx1, bx1) - max(rx0, bx0)
        if h_overlap <= 10.0:
            continue
        txt = _box_text_preview(b)
        if not _FIGURE_CAPTION_RE.match(txt):
            continue
        if (0.0 <= ry0 - by1 <= 36.0) or (0.0 <= by0 - ry1 <= 28.0):
            return True
    return False


def _recover_missing_visuals(
    page,
    boxes: list[dict[str, Any]],
    is_scanned: bool,
) -> list[dict[str, Any]]:
    """Recover raster images and vector-only graphics (charts, signatures) missed by ML layout."""
    if is_scanned:
        return boxes

    page_area = max(1.0, page.rect.width * page.rect.height)
    result = list(boxes)

    def _is_covered(rect: tuple[float, float, float, float], classes: set[str], thresh: float = 0.40) -> bool:
        area = _rect_area(rect)
        if area <= 0:
            return True
        for b in result:
            if b.get("boxclass") not in classes:
                continue
            if _intersect_area(rect, _box_rect(b)) / area >= thresh:
                return True
        return False

    # 1. Raster images (including Form-XObject / xref == 0 inline images)
    for info in page.get_image_info(xrefs=True):
        bbox = info.get("bbox")
        if not bbox:
            continue
        r = (float(bbox[0]), float(bbox[1]), float(bbox[2]), float(bbox[3]))
        w, h = r[2] - r[0], r[3] - r[1]
        area = w * h
        if w < 18.0 or h < 14.0 or area > page_area * 0.85:
            continue
        if _is_covered(r, {"picture", "table"}, thresh=0.40):
            continue
        result.append(
            {
                "x0": r[0],
                "y0": r[1],
                "x1": r[2],
                "y1": r[3],
                "boxclass": "picture",
                "image": None,
                "table": None,
                "max_fontsize": None,
                "header_level": 0,
                "textlines": [],
                "_synthetic": "raster",
            }
        )

    # 2. Vector drawing clusters (charts, diagrams, handwritten signatures)
    try:
        clusters = page.cluster_drawings()
    except Exception:
        clusters = []

    for cl in clusters:
        r = (float(cl[0]), float(cl[1]), float(cl[2]), float(cl[3]))
        w, h = r[2] - r[0], r[3] - r[1]
        area = w * h
        if w < 24.0 or h < 18.0 or area > page_area * 0.85:
            continue
        if _is_covered(r, {"picture", "table"}, thresh=0.35):
            continue

        # Check overlap with existing text/header/list blocks so full-width callout boxes
        # or form frames aren't turned into static pictures.
        text_overlap = 0.0
        for b in result:
            if b.get("boxclass") in {"text", "section-header", "list-item", "title", "formula", "footnote"}:
                text_overlap += _intersect_area(r, _box_rect(b))

        near_fig_cap = _has_nearby_figure_caption(r, result)
        if text_overlap / max(1.0, area) > 0.45 and not near_fig_cap:
            continue

        # Skip pure solid-filled background rectangles/banners with no internal strokes
        if not near_fig_cap and h < 60.0 and w > page.rect.width * 0.65:
            continue

        # Skip thin form input boxes containing no vector strokes inside
        # (Allow signatures/charts: check drawing path item count inside cluster)
        clip_drawings = [
            d for d in page.get_drawings()
            if _intersect_area(tuple(d["rect"]), r) / max(1.0, _rect_area(tuple(d["rect"]))) > 0.5
        ]
        if len(clip_drawings) == 1 and not near_fig_cap:
            items = clip_drawings[0].get("items") or []
            # Single plain rectangle = border/input box, not a chart or signature
            if len(items) == 1 and items[0][0] == "re":
                continue

        result.append(
            {
                "x0": r[0],
                "y0": r[1],
                "x1": r[2],
                "y1": r[3],
                "boxclass": "picture",
                "image": None,
                "table": None,
                "max_fontsize": None,
                "header_level": 0,
                "textlines": [],
                "_synthetic": "vector",
            }
        )

    # 3. Drop spurious text/caption-less boxes mostly contained inside a picture box
    pic_rects = [_box_rect(b) for b in result if b.get("boxclass") == "picture"]
    cleaned: list[dict[str, Any]] = []
    for b in result:
        cls = b.get("boxclass", "")
        if cls in {"text", "list-item", "formula"} and pic_rects:
            br = _box_rect(b)
            barea = _rect_area(br)
            if barea > 0:
                max_cov = max(_intersect_area(br, pr) / barea for pr in pic_rects)
                if max_cov >= 0.78:
                    continue
        cleaned.append(b)

    return cleaned


def _detect_two_col_gutter(
    page_w: float,
    body_boxes: list[dict[str, Any]],
) -> float | None:
    """Detect a vertical whitespace gutter splitting body boxes into two side-by-side columns."""
    if len(body_boxes) < 4:
        return None

    low_x = page_w * 0.40
    high_x = page_w * 0.60

    # Collect candidate split x coordinates from box edges near page center
    edges: list[float] = []
    for b in body_boxes:
        x0, _, x1, _ = _box_rect(b)
        if low_x <= x1 <= high_x:
            edges.append(x1)
        if low_x <= x0 <= high_x:
            edges.append(x0)

    candidates = sorted(set([page_w * 0.5] + edges))
    best: tuple[int, float, float] | None = None  # (score, gutter_width, gx)

    for gx in candidates:
        left = [b for b in body_boxes if b["x1"] <= gx + 4.0]
        right = [b for b in body_boxes if b["x0"] >= gx - 4.0]
        if len(left) < 2 or len(right) < 2:
            continue

        # Must actually coexist vertically (side-by-side), not top half vs bottom half
        vertical_pairs = 0
        for lb in left:
            for rb in right:
                ov = min(lb["y1"], rb["y1"]) - max(lb["y0"], rb["y0"])
                if ov > 12.0:
                    vertical_pairs += 1
        if vertical_pairs == 0:
            continue

        max_lx1 = max(b["x1"] for b in left)
        min_rx0 = min(b["x0"] for b in right)
        gutter_w = min_rx0 - max_lx1
        if gutter_w < 6.0:
            continue

        # Check horizontal overlap across boxes that supposedly sit in left/right columns
        mid_gx = (max_lx1 + min_rx0) * 0.5
        if not (low_x <= mid_gx <= high_x):
            continue

        score = min(len(left), len(right)) * 10 + vertical_pairs
        cand = (score, gutter_w, mid_gx)
        if best is None or cand > best:
            best = cand

    return best[2] if best is not None else None


def _compute_col_bounds(
    left_boxes: list[dict[str, Any]],
    right_boxes: list[dict[str, Any]],
    gx: float,
    page_w: float,
    fallback_margin: float = 45.0,
) -> tuple[list[tuple[float, float]], float]:
    lx0 = min((b["x0"] for b in left_boxes), default=fallback_margin)
    lx1 = max((b["x1"] for b in left_boxes), default=gx - 7.0)
    if right_boxes:
        rx0 = min(b["x0"] for b in right_boxes)
        rx1 = max(b["x1"] for b in right_boxes)
    else:
        rx0 = gx + max(7.0, gx - lx1)
        rx1 = page_w - lx0
    gutter = max(8.0, rx0 - lx1)
    # Clamp slightly so narrow right cols still match sibling width
    lw = max(80.0, lx1 - lx0)
    rw = max(80.0, rx1 - rx0)
    if abs(lw - rw) > 35.0 and not right_boxes:
        rw = lw
        rx1 = rx0 + rw
    return [(lx0, lx1), (rx0, rx1)], gutter


def partition_page_bands(
    page_w: float,
    page_h: float,
    boxes: list[dict[str, Any]],
    doc_two_col_hint: float | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[RawBand], float | None]:
    """Separate headers/footers and partition body boxes into 1-col and 2-col RawBands."""
    headers: list[dict[str, Any]] = []
    footers: list[dict[str, Any]] = []
    body: list[dict[str, Any]] = []

    for b in boxes:
        if _is_empty_side_artifact(b, page_w):
            continue
        cls = b.get("boxclass", "")
        y0, y1 = float(b["y0"]), float(b["y1"])
        if cls == "page-header" and y1 <= page_h * 0.14:
            headers.append(b)
        elif cls == "page-footer" and y0 >= page_h * 0.86:
            footers.append(b)
        else:
            body.append(b)

    gx = _detect_two_col_gutter(page_w, body)
    used_hint = False

    # Support half-page trailing pages (e.g. IEEE paper final page with only left column filled)
    if gx is None and doc_two_col_hint is not None and len(body) >= 2:
        if all(float(b["x1"]) <= doc_two_col_hint + 8.0 for b in body):
            gx = doc_two_col_hint
            used_hint = True

    if gx is None:
        if not body:
            return headers, footers, [], None
        bx0 = min(float(b["x0"]) for b in body)
        bx1 = max(float(b["x1"]) for b in body)
        body_sorted = sorted(body, key=lambda b: (round(float(b["y0"]), 1), float(b["x0"])))
        band = RawBand(
            columns=1,
            y0=min(float(b["y0"]) for b in body_sorted),
            y1=max(float(b["y1"]) for b in body_sorted),
            col_bounds_pt=[(bx0, bx1)],
            left_boxes=body_sorted,
            right_boxes=[],
        )
        return headers, footers, [band], None

    # Classify each body box relative to gutter gx
    classified: list[tuple[str, dict[str, Any]]] = []
    for b in body:
        x0, _, x1, _ = _box_rect(b)
        if x1 <= gx + 6.0:
            side = "left"
        elif x0 >= gx - 6.0:
            side = "right"
        else:
            side = "full"
        classified.append((side, b))

    # Build contiguous top-to-bottom bands
    # First assign full-width boxes their y spans, then bucket left/right boxes between them
    full_items = sorted(
        [b for side, b in classified if side == "full"],
        key=lambda b: (float(b["y0"]), float(b["x0"])),
    )
    lr_items = [(side, b) for side, b in classified if side in {"left", "right"}]

    def _make_full_band(fboxes: list[dict[str, Any]]) -> RawBand:
        sboxes = sorted(fboxes, key=lambda b: (round(float(b["y0"]), 1), float(b["x0"])))
        fx0 = min(float(b["x0"]) for b in sboxes)
        fx1 = max(float(b["x1"]) for b in sboxes)
        return RawBand(
            columns=1,
            y0=min(float(b["y0"]) for b in sboxes),
            y1=max(float(b["y1"]) for b in sboxes),
            col_bounds_pt=[(fx0, fx1)],
            left_boxes=sboxes,
        )

    def _make_two_col_band(items: list[tuple[str, dict[str, Any]]]) -> RawBand:
        lboxes = sorted([b for s, b in items if s == "left"], key=lambda b: (float(b["y0"]), float(b["x0"])))
        rboxes = sorted([b for s, b in items if s == "right"], key=lambda b: (float(b["y0"]), float(b["x0"])))
        bounds, gutter = _compute_col_bounds(lboxes, rboxes, gx, page_w)
        all_b = lboxes + rboxes
        # If one side is completely empty (and not a trailing half-page hint), demote to 1-col
        cols = 2 if (lboxes and rboxes) or used_hint else 1
        if cols == 1:
            sboxes = sorted(all_b, key=lambda b: (float(b["y0"]), float(b["x0"])))
            return RawBand(
                columns=1,
                y0=min(float(b["y0"]) for b in sboxes),
                y1=max(float(b["y1"]) for b in sboxes),
                col_bounds_pt=[(min(b["x0"] for b in sboxes), max(b["x1"] for b in sboxes))],
                left_boxes=sboxes,
            )
        return RawBand(
            columns=2,
            y0=min(float(b["y0"]) for b in all_b),
            y1=max(float(b["y1"]) for b in all_b),
            col_bounds_pt=bounds,
            gutter_pt=gutter,
            left_boxes=lboxes,
            right_boxes=rboxes,
        )

    # Sweep by vertical bands separated by full-width items
    # Group overlapping/adjacent full-width items that have no left/right item strictly between them
    events: list[tuple[float, str, Any]] = []
    for fb in full_items:
        events.append((float(fb["y0"]), "full", fb))
    for side, b in lr_items:
        events.append((float(b["y0"]), side, b))
    events.sort(key=lambda e: (e[0], 0 if e[1] == "full" else 1))

    bands: list[RawBand] = []
    cur_full: list[dict[str, Any]] = []
    cur_lr: list[tuple[str, dict[str, Any]]] = []

    for _, kind, box in events:
        if kind == "full":
            if cur_lr:
                # Only close the 2-col band if this full box actually sits below the lr boxes
                lr_max_y = max(float(b["y1"]) for _, b in cur_lr)
                if float(box["y0"]) >= lr_max_y - 12.0:
                    bands.append(_make_two_col_band(cur_lr))
                    cur_lr = []
                    cur_full.append(box)
                else:
                    # Slight overlap (e.g., heading touching center gutter slightly) -> keep above/with lr
                    cur_full.append(box)
            else:
                cur_full.append(box)
        else:
            if cur_full:
                bands.append(_make_full_band(cur_full))
                cur_full = []
            cur_lr.append((kind, box))

    if cur_full:
        bands.append(_make_full_band(cur_full))
    if cur_lr:
        bands.append(_make_two_col_band(cur_lr))

    return headers, footers, bands, (None if used_hint else gx)


def _ocr_scanned_page_to_doc(doc, page_idx: int, tmp_dir: str):
    """Run ocrmypdf (Tesseract + deskew) on a single scanned page for crisp text + layout."""
    from pathlib import Path
    import pymupdf

    single_in = Path(tmp_dir) / f"scan_in_{page_idx}.pdf"
    single_out = Path(tmp_dir) / f"scan_out_{page_idx}.pdf"
    sub = pymupdf.open()
    sub.insert_pdf(doc, from_page=page_idx, to_page=page_idx)
    sub.save(str(single_in))
    sub.close()
    common.ocr_pdf(single_in, single_out, skip_text=False, deskew=True)
    return pymupdf.open(str(single_out))


def analyze_document(doc) -> list[RawPageLayout]:
    """Run offline ONNX pymupdf.layout across all pages with hybrid OCR & visual recovery."""
    import tempfile
    import pymupdf.layout  # noqa: F401 — activates pymupdf._get_layout
    import pymupdf4llm

    total = len(doc)
    digital_pages: list[int] = []
    scanned_pages: list[int] = []

    for idx in range(total):
        if common.pdf_page_is_scanned(doc[idx]):
            scanned_pages.append(idx)
        else:
            digital_pages.append(idx)

    raw_by_page: dict[int, dict[str, Any]] = {}
    sink = io.StringIO()

    with contextlib.redirect_stdout(sink), contextlib.redirect_stderr(sink):
        if digital_pages:
            raw_json = pymupdf4llm.to_json(doc, pages=digital_pages, use_ocr=False)
            parsed = json.loads(raw_json)
            for p_idx, p_data in zip(digital_pages, parsed.get("pages", [])):
                raw_by_page[p_idx] = p_data

        if scanned_pages:
            with tempfile.TemporaryDirectory(prefix="docconv_ml_ocr_", ignore_cleanup_errors=True) as tmp_dir:
                for p_idx in scanned_pages:
                    try:
                        ocr_doc = _ocr_scanned_page_to_doc(doc, p_idx, tmp_dir)
                        try:
                            raw_json = pymupdf4llm.to_json(ocr_doc, pages=[0], use_ocr=False)
                            parsed = json.loads(raw_json)
                            pages_out = parsed.get("pages", [])
                            if pages_out:
                                raw_by_page[p_idx] = pages_out[0]
                        finally:
                            ocr_doc.close()
                    except Exception:
                        # Fallback to pymupdf4llm built-in OCR if ocrmypdf fails
                        raw_json = pymupdf4llm.to_json(doc, pages=[p_idx], use_ocr=True)
                        parsed = json.loads(raw_json)
                        pages_out = parsed.get("pages", [])
                        if pages_out:
                            raw_by_page[p_idx] = pages_out[0]

    # Two-pass hint: know if majority/earlier pages are 2-column for trailing half-pages
    doc_two_col_hint: float | None = None
    layouts: list[RawPageLayout] = []
    scanned_set = set(scanned_pages)

    for idx in range(total):
        page = doc[idx]
        p_data = raw_by_page.get(idx, {})
        page_w = float(p_data.get("width") or page.rect.width)
        page_h = float(p_data.get("height") or page.rect.height)
        is_scanned = idx in scanned_set
        raw_boxes = list(p_data.get("boxes") or [])
        recovered = _recover_missing_visuals(page, raw_boxes, is_scanned=is_scanned)

        headers, footers, bands, detected_gx = partition_page_bands(
            page_w=page_w,
            page_h=page_h,
            boxes=recovered,
            doc_two_col_hint=doc_two_col_hint,
        )
        if detected_gx is not None:
            doc_two_col_hint = detected_gx

        layouts.append(
            RawPageLayout(
                page_num=idx,
                width_pt=page_w,
                height_pt=page_h,
                is_scanned=is_scanned,
                headers=headers,
                footers=footers,
                bands=bands,
                all_boxes=recovered,
            )
        )

    return layouts
