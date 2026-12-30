"""Supported document format definitions and path helpers."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class SourceGroup:
    key: str
    label: str
    extensions: tuple[str, ...]


@dataclass(frozen=True)
class TargetFormat:
    key: str
    ext: str
    label: str
    group: str


SOURCE_GROUPS: tuple[SourceGroup, ...] = (
    SourceGroup("1", "Word (.docx / .doc)", (".docx", ".doc")),
    SourceGroup("2", "Excel (.xlsx / .xls)", (".xlsx", ".xls")),
    SourceGroup("3", "PowerPoint (.pptx / .ppt)", (".pptx", ".ppt")),
    SourceGroup("4", "PDF (.pdf)", (".pdf",)),
    SourceGroup(
        "5",
        "Image (.png / .jpg / .webp / .tiff / .bmp)",
        (".png", ".jpg", ".jpeg", ".webp", ".tiff", ".tif", ".bmp"),
    ),
)

TARGET_FORMATS: tuple[TargetFormat, ...] = (
    TargetFormat("1", ".docx", "Word Document (.docx)", "word"),
    TargetFormat("2", ".xlsx", "Excel Spreadsheet (.xlsx)", "excel"),
    TargetFormat("3", ".pptx", "PowerPoint Presentation (.pptx)", "powerpoint"),
    TargetFormat("4", ".pdf", "PDF Document (.pdf)", "pdf"),
    TargetFormat("5", ".png", "PNG Image (.png)", "image"),
    TargetFormat("6", ".jpg", "JPEG Image (.jpg)", "image"),
    TargetFormat("7", ".webp", "WebP Image (.webp)", "image"),
    TargetFormat("8", ".tiff", "TIFF Image (.tiff)", "image"),
    TargetFormat("9", ".bmp", "BMP Image (.bmp)", "image"),
)

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".tiff", ".tif", ".bmp"}
WORD_EXTS = {".docx", ".doc"}
EXCEL_EXTS = {".xlsx", ".xls"}
PPT_EXTS = {".pptx", ".ppt"}


def ext_group(ext: str) -> str:
    ext = ext.lower()
    if ext in WORD_EXTS:
        return "word"
    if ext in EXCEL_EXTS:
        return "excel"
    if ext in PPT_EXTS:
        return "powerpoint"
    if ext == ".pdf":
        return "pdf"
    if ext in IMAGE_EXTS:
        return "image"
    raise ValueError(f"Unsupported extension: {ext}")


def pillow_format_name(ext: str) -> str:
    return {
        ".png": "PNG",
        ".jpg": "JPEG",
        ".jpeg": "JPEG",
        ".webp": "WEBP",
        ".tiff": "TIFF",
        ".tif": "TIFF",
        ".bmp": "BMP",
    }[ext.lower()]


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem, suffix = path.stem, path.suffix
    idx = 1
    while True:
        candidate = path.with_name(f"{stem}_{idx}{suffix}")
        if not candidate.exists():
            return candidate
        idx += 1
