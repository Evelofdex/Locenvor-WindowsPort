"""Extract tables (incl. merged & nested), callouts, and fallback text from DOCX into XLSX."""

from __future__ import annotations

import re
from pathlib import Path

from converters.common import sanitize_sheet_title, style_excel_sheet

_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _direct_cell_text(tc) -> str:
    """Extract paragraph text directly inside a <w:tc>, excluding nested <w:tbl>."""
    parts: list[str] = []
    for child in tc:
        if child.tag == f"{_W_NS}p":
            texts = [t.text for t in child.iter(f"{_W_NS}t") if t.text]
            line = "".join(texts).strip()
            if line:
                parts.append(line)
    return "\n".join(parts)


def _cell_fill_hex(tc) -> str | None:
    tcPr = tc.find(f"{_W_NS}tcPr")
    if tcPr is None:
        return None
    shd = tcPr.find(f"{_W_NS}shd")
    if shd is None:
        return None
    fill = (shd.get(f"{_W_NS}fill") or "").strip().upper()
    if not fill or fill in {"AUTO", "FFFFFF", "000000"}:
        return None
    return fill if len(fill) == 6 else None


def _parse_docx_table(table) -> tuple[list[list[str]], list[tuple[int, int, int, int]], dict[tuple[int, int], str], list[tuple[str, object]]]:
    """
    Parse a python-docx Table XML element into:
      - grid: 2D list of text values (only top-left of merged spans populated)
      - merges: list of (min_row, min_col, max_row, max_col) 1-based spans
      - fills: mapping (row_1based, col_1based) -> RGB hex (6 chars)
      - nested: list of (label_text, nested_tbl_element)
    """
    from docx.oxml.ns import qn

    tbl = table._tbl if hasattr(table, "_tbl") else table
    tr_elems = [child for child in tbl if child.tag == f"{_W_NS}tr"]
    if not tr_elems:
        return [], [], {}, []

    # First pass: expand each row's <w:tc> using w:gridSpan
    raw_rows: list[list[tuple[object, str | None]]] = []
    max_cols = 0
    for tr in tr_elems:
        row_cells: list[tuple[object, str | None]] = []
        for tc in tr:
            if tc.tag != f"{_W_NS}tc":
                continue
            tcPr = tc.find(f"{_W_NS}tcPr")
            span = 1
            vmerge: str | None = None
            if tcPr is not None:
                gs = tcPr.find(f"{_W_NS}gridSpan")
                if gs is not None and gs.get(qn("w:val")):
                    try:
                        span = max(1, int(gs.get(qn("w:val"))))
                    except ValueError:
                        span = 1
                vm = tcPr.find(f"{_W_NS}vMerge")
                if vm is not None:
                    vmerge = vm.get(qn("w:val")) or "continue"
            for _ in range(span):
                row_cells.append((tc, vmerge))
        raw_rows.append(row_cells)
        max_cols = max(max_cols, len(row_cells))

    n_rows = len(raw_rows)
    grid = [["" for _ in range(max_cols)] for _ in range(n_rows)]
    fills: dict[tuple[int, int], str] = {}
    nested: list[tuple[str, object]] = []

    seen_tc_ids: set[int] = set()
    # Map (r0, c0) -> origin (r0, c0) for merge computation
    owner: list[list[int]] = [[-1 for _ in range(max_cols)] for _ in range(n_rows)]
    origin_map: dict[int, tuple[int, int, int, int]] = {}  # id -> (r1, c1, r2, c2) 0-based

    for r_idx, row_cells in enumerate(raw_rows):
        for c_idx, (tc, vmerge) in enumerate(row_cells):
            if vmerge == "continue" and r_idx > 0 and owner[r_idx - 1][c_idx] != -1:
                tc_key = owner[r_idx - 1][c_idx]
            else:
                tc_key = id(tc)

            owner[r_idx][c_idx] = tc_key
            if tc_key not in origin_map:
                origin_map[tc_key] = (r_idx, c_idx, r_idx, c_idx)
            else:
                r1, c1, r2, c2 = origin_map[tc_key]
                origin_map[tc_key] = (min(r1, r_idx), min(c1, c_idx), max(r2, r_idx), max(c2, c_idx))

            if id(tc) not in seen_tc_ids:
                seen_tc_ids.add(id(tc))
                r1, c1, _, _ = origin_map[tc_key]
                txt = _direct_cell_text(tc)
                if r1 == r_idx and c1 == c_idx:
                    grid[r_idx][c_idx] = txt
                fill_hex = _cell_fill_hex(tc)
                if fill_hex:
                    fills[(r_idx + 1, c_idx + 1)] = fill_hex
                for child in tc:
                    if child.tag == f"{_W_NS}tbl":
                        label = txt or ""
                        nested.append((label, child))

    # Propagate fill to merged cells and collect merges
    merges: list[tuple[int, int, int, int]] = []
    for r1, c1, r2, c2 in origin_map.values():
        if r2 > r1 or c2 > c1:
            merges.append((r1 + 1, c1 + 1, r2 + 1, c2 + 1))
            base_fill = fills.get((r1 + 1, c1 + 1))
            if base_fill:
                for rr in range(r1 + 1, r2 + 2):
                    for cc in range(c1 + 1, c2 + 2):
                        fills.setdefault((rr, cc), base_fill)

    return grid, merges, fills, nested


def _write_table_sheet(
    ws,
    grid: list[list[str]],
    merges: list[tuple[int, int, int, int]],
    fills: dict[tuple[int, int], str],
    *,
    banner: str | None = None,
    has_header: bool = True,
) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill

    row_offset = 0
    num_cols = max((len(r) for r in grid), default=1)
    if banner:
        ws.cell(row=1, column=1, value=banner)
        if num_cols > 1:
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
        cell = ws.cell(row=1, column=1)
        cell.font = Font(name="Calibri", size=11, bold=True, color="1F4E79")
        cell.fill = PatternFill(fill_type="solid", fgColor="E9EFF7")
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
        row_offset = 1

    for r_idx, row in enumerate(grid, start=1 + row_offset):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)

    for (r_1, c_1), hex_rgb in fills.items():
        cell = ws.cell(row=r_1 + row_offset, column=c_1)
        cell.fill = PatternFill(fill_type="solid", fgColor=hex_rgb)

    for r1, c1, r2, c2 in merges:
        ws.merge_cells(
            start_row=r1 + row_offset,
            start_column=c1,
            end_row=r2 + row_offset,
            end_column=c2,
        )

    # Check if top row spans multiple columns (e.g., Torque header) -> keep header_rows=1
    if banner:
        # Style banner lightly, let table rows start at row 2
        style_excel_sheet(
            ws,
            header_rows=2,
            has_header=False,
            preserve_fills=True,
            freeze_header=False,
        )
        # Re-style banner row + table header row cleanly
        ws.cell(row=1, column=1).font = Font(name="Calibri", size=11, bold=True, color="1F4E79")
        ws.cell(row=1, column=1).fill = PatternFill(fill_type="solid", fgColor="E9EFF7")
        if has_header and len(grid) >= 2:
            for c_idx in range(1, num_cols + 1):
                c = ws.cell(row=2, column=c_idx)
                c.fill = PatternFill(fill_type="solid", fgColor="1F4E79")
                c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    else:
        style_excel_sheet(
            ws,
            header_rows=1,
            has_header=has_header,
            preserve_fills=True,
            freeze_header=has_header and len(grid) > 2,
        )


def _short_label(raw: str, fallback: str) -> str:
    txt = re.sub(r"^\d+(\.\d+)*\s*", "", (raw or "").strip())
    txt = re.sub(r"^Appendix\s+[A-Z]\s*[—–-]\s*", "", txt, flags=re.IGNORECASE)
    txt = re.sub(r"\([^)]*\)", "", txt).strip()
    return txt or fallback


def convert(src: Path, dest: Path) -> list[Path]:
    from docx import Document
    import openpyxl

    doc = Document(src)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    existing_names: set[str] = set()
    callouts: list[tuple[str, str]] = []
    current_heading = ""
    table_count = 0

    for child in doc.element.body:
        if child.tag == f"{_W_NS}p":
            texts = [t.text for t in child.iter(f"{_W_NS}t") if t.text]
            text = "".join(texts).strip()
            if not text:
                continue
            pPr = child.find(f"{_W_NS}pPr")
            pStyle = pPr.find(f"{_W_NS}pStyle") if pPr is not None else None
            style_val = (pStyle.get(f"{_W_NS}val") or "").lower() if pStyle is not None else ""
            if style_val.startswith("heading") or style_val == "title":
                current_heading = text
        elif child.tag == f"{_W_NS}tbl":
            table_count += 1
            grid, merges, fills, nested = _parse_docx_table(child)
            if not grid:
                continue

            # Flatten nested-table-only wrapper (e.g. Appendix B: label cell + nested table cell)
            if len(grid) == 1 and nested:
                outer_texts = [t.strip() for t in grid[0] if t and t.strip()]
                banner = " — ".join(outer_texts) if outer_texts else None
                for n_idx, (n_label, n_tbl) in enumerate(nested, start=1):
                    n_grid, n_merges, n_fills, _ = _parse_docx_table(n_tbl)
                    if not n_grid:
                        continue
                    base_title = _short_label(current_heading, f"Table_{table_count}")
                    if len(nested) > 1:
                        base_title = f"{base_title}_{n_idx}"
                    sheet_title = sanitize_sheet_title(base_title, existing_names)
                    ws = wb.create_sheet(title=sheet_title)
                    _write_table_sheet(
                        ws,
                        n_grid,
                        n_merges,
                        n_fills,
                        banner=banner or (n_label or None),
                        has_header=len(n_grid) > 1,
                    )
                continue

            # Collect 1x1 callout boxes (WARNING / NOTE) into a single Notes sheet
            if len(grid) == 1 and len(grid[0]) == 1 and not nested:
                val = (grid[0][0] or "").strip()
                if val:
                    callouts.append((current_heading or f"Note {len(callouts) + 1}", val))
                continue

            base_title = _short_label(current_heading, f"Table_{table_count}")
            if table_count == 1 and not current_heading:
                base_title = "Document Info"
            sheet_title = sanitize_sheet_title(base_title, existing_names)
            ws = wb.create_sheet(title=sheet_title)

            # Decide if row 1 is a header row (cover key-value table with 2 cols and no fill stays body)
            is_kv_cover = (
                table_count == 1
                and len(grid[0]) == 2
                and not current_heading
                and (1, 1) not in fills
            )
            _write_table_sheet(
                ws,
                grid,
                merges,
                fills,
                has_header=(len(grid) > 1 and not is_kv_cover),
            )

            # Any additional nested tables inside multi-row tables become companion sheets
            for n_idx, (n_label, n_tbl) in enumerate(nested, start=1):
                n_grid, n_merges, n_fills, _ = _parse_docx_table(n_tbl)
                if not n_grid:
                    continue
                n_title = sanitize_sheet_title(f"{base_title}_Sub{n_idx}", existing_names)
                n_ws = wb.create_sheet(title=n_title)
                _write_table_sheet(
                    n_ws,
                    n_grid,
                    n_merges,
                    n_fills,
                    banner=n_label or None,
                    has_header=len(n_grid) > 1,
                )

    if callouts:
        ws = wb.create_sheet(title=sanitize_sheet_title("Callouts & Notes", existing_names))
        ws.append(["Section", "Callout Text"])
        for sec, txt in callouts:
            ws.append([sec, txt])
        style_excel_sheet(ws, header_rows=1, has_header=True, freeze_header=True)

    if not wb.sheetnames:
        ws = wb.create_sheet(title="Document_Text")
        ws.append(["Content"])
        for para in doc.paragraphs:
            if para.text.strip():
                ws.append([para.text.strip()])
        style_excel_sheet(ws, header_rows=1, has_header=True)

    wb.save(dest)
    return [dest]
