---
name: locenvor
description: >-
  Convert documents and images 100% offline on Windows using Locenvor's local
  one-liner CLI (`locenvor` or `core.py`). Supports Word (`docx`, `doc`),
  Excel (`xlsx`, `xls`), PowerPoint (`pptx`, `ppt`), `pdf` (including offline
  OCR for scanned documents), and images (`png`, `jpg`, `jpeg`, `webp`, `tiff`,
  `tif`, `bmp`). Use this skill whenever the user asks to convert, turn, or
  export local document or image files into another format without uploading
  them to online services.
---

# Locenvor — Offline Document Converter (Windows)

Run Locenvor strictly in **non-interactive one-liner mode** so commands finish
cleanly without opening a browser UI or waiting on terminal prompts.

## 1. Pre-Flight Check

Check whether the `locenvor` launcher is on `PATH`:

```powershell
# PowerShell
Get-Command locenvor -ErrorAction SilentlyContinue
```

```cmd
:: Command Prompt (CMD)
where locenvor
```

- If found, invoke `locenvor`.
- If not found (running directly from a cloned repo), invoke `python <repo>\core.py`.
- If neither exists, or Locenvor reports missing dependencies, **do not** install
  packages silently — ask the user to run `python install.py` (or `setup.bat`) or
  `python check_deps.py` interactively.

## 2. Agent Execution Rules

1. **Always pass `-i` and `-t`** so Locenvor runs in one-liner mode. Never run
   bare `locenvor`, `--gui`, `--gui-setup`, `--cli`, `--menu`, or `--web` from an agent.
2. **Always pass `-q` (`--quiet`)** to suppress ANSI spinner output and print
   only the final saved file or folder path(s) to stdout.
3. **Never pass `--overwrite` by default.** Only include it when the user
   explicitly asks to replace existing output files.
4. **Choose the right engine when converting to `.docx`:**
   - `PDF -> DOCX`: use `--pdf-mode ml` for academic, multi-column,
     complex-table, mixed-figure, or scanned PDFs; use `--pdf-mode classic`
     (default) for fast, simple/flyer layouts.
   - `Image -> DOCX`: use `--image-docx-mode ocr` (default) for editable OCR
     text, or `--image-docx-mode embed` to place the image directly inside the
     document.

## 3. CLI Flags & Supported Formats

| Flag | Purpose |
| :--- | :--- |
| `-i`, `--input PATH` | Source document or image path (required). |
| `-t`, `--to FORMAT [FORMAT ...]` | Target format(s): comma-separated, space-separated, or `all` (required). |
| `-o`, `--output PATH` | Output file path (single target) or output directory. Defaults to source directory. |
| `--pdf-mode {classic,ml}` | `PDF -> DOCX` engine (`classic` default, or `ml` hybrid PyMuPDF + ONNX layout). |
| `--image-docx-mode {ocr,embed}` | `Image -> DOCX` mode (`ocr` default, or `embed`). |
| `--overwrite` | Overwrite existing outputs instead of auto-suffixing (`_1`, `_2`, ...). |
| `-q`, `--quiet` | Suppress banner/spinner; print only output path(s) and errors. |
| `-h`, `--help` | Show CLI help and launcher modes. |

- **Supported input extensions:** `.docx`, `.doc`, `.xlsx`, `.xls`, `.pptx`,
  `.ppt`, `.pdf`, `.png`, `.jpg`, `.jpeg`, `.webp`, `.tiff`, `.tif`, `.bmp`
- **Supported target formats:** `docx`, `xlsx`, `pptx`, `pdf`, `png`, `jpg`,
  `webp`, `tiff`, `bmp` (or `all`)
- **Normalization notes:** `.jpeg` normalizes to `.jpg` and `.tif` to `.tiff`.
  Target format cannot match the source file's extension.

## 4. Common One-Liner Recipes

```powershell
# Single conversion (output saved beside the source file)
locenvor -i "report.pdf" -t docx -q

# Academic / multi-column / scanned PDF -> DOCX using offline ML Hybrid
locenvor -i "paper.pdf" -t docx --pdf-mode ml -o "output\" -q

# Image -> DOCX (embed image instead of running OCR)
locenvor -i "scan.png" -t docx --image-docx-mode embed -q

# Multi-target conversion into an output directory
locenvor -i "slides.pptx" -t pdf png -o "output\" -q

# Convert to all supported target formats (excluding source extension)
locenvor -i "notes.docx" -t all -o "output\" -q

# Overwrite an existing target file (only when explicitly requested)
locenvor -i "report.pdf" -t png -o "output\" --overwrite -q
```

## 5. Verification & Error Handling

- **Exit codes:**
  - `0` — Conversion succeeded.
  - `2` — Invalid input path, unsupported format, or bad flag combination.
  - `1` — Conversion failed or a required dependency is missing.
- **Verify the result:** Confirm the path printed on stdout by `-q` exists and
  is non-empty. For multi-page image exports (e.g., multi-page `PDF -> PNG`),
  Locenvor prints the output folder path — list the files inside it to confirm.
- **Missing dependencies:** If stderr reports missing dependencies from
  `fast_checkDeps.py`, surface the missing list and ask the user to run
  `python check_deps.py` (do not install dependencies automatically).
