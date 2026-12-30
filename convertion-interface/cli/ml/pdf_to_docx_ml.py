"""Public entry point for the offline hybrid PyMuPDF + ONNX ML PDF -> DOCX converter."""

from __future__ import annotations

import tempfile
from pathlib import Path

from . import content_extractor, docx_builder, layout_analyzer


def convert(src: Path, dest: Path) -> list[Path]:
    """Convert a PDF file to an editable DOCX using pymupdf.layout ONNX + PyMuPDF."""
    import pymupdf

    src_doc = pymupdf.open(src)
    try:
        needs_bake = any(pg.first_widget or pg.first_annot for pg in src_doc)
        if needs_bake:
            with tempfile.TemporaryDirectory(prefix="docconv_ml_", ignore_cleanup_errors=True) as tmp_str:
                baked_path = Path(tmp_str) / f"{src.stem}_baked.pdf"
                src_doc.bake(annots=True, widgets=True)
                src_doc.save(str(baked_path))
                work_doc = pymupdf.open(baked_path)
                try:
                    raw_pages = layout_analyzer.analyze_document(work_doc)
                    doc_ir = content_extractor.extract_document(work_doc, raw_pages, pdf_path=str(baked_path))
                    docx_builder.build_docx(doc_ir, dest)
                finally:
                    work_doc.close()
        else:
            raw_pages = layout_analyzer.analyze_document(src_doc)
            doc_ir = content_extractor.extract_document(src_doc, raw_pages, pdf_path=str(src))
            docx_builder.build_docx(doc_ir, dest)
    finally:
        src_doc.close()

    return [dest]
