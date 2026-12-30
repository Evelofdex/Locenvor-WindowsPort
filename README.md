![Locenvor — Offline, Local, Private Document Converter](assets/readme/locenvor-banner.png)

A 100% offline, local **Windows** document converter with a browser UI, a Start Menu / Windows Search shortcut, and a terminal CLI — your choice to operate Locenvor your way.

And the most important thing about it: it is free and private, meaning no files ever leave your machine or get read by anyone else.

## Supported Formats

Convert across 5 format groups:

- **Word:** `.docx`, `.doc`
- **Excel:** `.xlsx`, `.xls`
- **PowerPoint:** `.pptx`, `.ppt`
- **PDF:** `.pdf` (includes offline OCR for scanned documents)
- **Images:** `.png`, `.jpg`, `.webp`, `.tiff`, `.bmp`

For `PDF -> DOCX`, Locenvor supports both **Classic** (`pdf2docx`) and **ML Hybrid** (PyMuPDF + offline ONNX layout) engines.

### "Classic and ML Hybrid? What's the difference?"

Classic uses the `pdf2docx` library with Locenvor's calibrated patches to convert `.pdf` to `.docx`.

The *ML Hybrid* engine uses a lightweight offline ML (Machine Learning) layout model alongside PyMuPDF for higher-accuracy conversion of complex, multi-column, or academic PDFs — while remaining 100% offline and local.

## Requirements (Windows 10 / 11)

- **Python 3.11–3.13** (3.12 recommended for binary wheels; `setup.bat` can install Python 3.12 automatically via `winget` if missing).
- External tools (**LibreOffice**, **Tesseract OCR**, **Ghostscript**) and Python packages are checked and installed automatically into a local `.venv` on first run via **`winget`** (also supports `choco` and `scoop`, or manual links if none is found).

Windows already includes the core fonts (`Arial`, `Times New Roman`, `Calibri`, `Cambria`, `Segoe UI`), so no extra font packages are needed.

## Install

Clone or download this repository, then either double-click **`setup.bat`** or run:

```powershell
git clone https://github.com/Evelofdex/Locenvor-WindowsPort.git
cd Locenvor-WindowsPort
python install.py
```

## What It Does

`install.py` copies the application files into per-user Windows locations (no administrator required for copying):

- **App files:** `%LOCALAPPDATA%\Locenvor\`
- **CLI launcher:** `%LOCALAPPDATA%\Locenvor\bin\locenvor.cmd` (added to your user `PATH`)
- **Start Menu / Windows Search shortcut:** `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Locenvor.lnk`

After installing, you can:
1. **Launch from Windows Search:** Press **`Win`**, type **`Locenvor`**, and press **Enter** — Locenvor starts silently in the background (no console window) and opens your default browser at `http://localhost:3000`.
2. **Launch from any new terminal:**
   ```powershell
   locenvor
   ```

On the first run, Locenvor interactively opens a setup console to check and install required Windows programs (**LibreOffice**, **Tesseract OCR**, **Ghostscript**) and Python libraries inside a local `.venv`.

If the browser does not open automatically, visit:
```text
http://localhost:3000
```

Or run in foreground to inspect logs:
```powershell
locenvor --web
```

If you run into an issue, feel free to reach out via Discord (linked on my GitHub profile: https://github.com/Evelofdex).

## Updating

Pull the latest changes (or re-clone) and run `python install.py` (or double-click `setup.bat`):

```powershell
git pull
python install.py
```

`install.py` replaces the app files, launcher, and Start Menu shortcut while **preserving** your existing `.venv\`, `config\`, and `logs\` so you don't need to reinstall dependencies or lose settings.

### "I want to try it before installing"

From the repository folder, run:

```powershell
python core.py
```

## Usage

### Launch Modes

```powershell
# Or press Win -> type "Locenvor" -> Enter
locenvor          # Open Local Web UI in background (http://localhost:3000)
locenvor --cli    # Open interactive terminal CLI
locenvor --menu   # Choose between CLI and Browser UI
locenvor --web    # Run Local Web UI in foreground (terminal logs)
locenvor --help   # Show all flags and options
```

In the Web UI:
- Drop or select a file (file type is auto-detected, or click **Select file type manually**).
![Locenvor — auto detect file type](assets/readme/drop-files.gif)

- Pick an output format (and engine mode when converting `PDF -> DOCX` or `Image -> DOCX`), then download the result manually.
![Locenvor — pick up format](assets/readme/pick-output-format.gif)

- Toggle **Light / Dark mode** next to **Close site** (saved to `config\settings.json`).
- Click **Close site** or simply close the browser tab — the local server stops automatically.
![Locenvor — light and dark theme](assets/readme/theme-modes.gif)

### One-Liner CLI

```powershell
# Single conversion
locenvor -i report.pdf -t docx

# PDF -> DOCX using the offline ML Hybrid engine
locenvor -i paper.pdf -t docx --pdf-mode ml -o out\

# Image -> DOCX (embed image instead of OCR)
locenvor -i scan.png -t docx --image-docx-mode embed

# Convert to multiple formats (or 'all')
locenvor -i slides.pptx -t pdf png
locenvor -i notes.docx -t all -o output\

# Overwrite existing files and suppress progress output
locenvor -i report.pdf -t png --overwrite -q
```

## "Can my AI Agent use Locenvor?"

Yes! Locenvor includes a ready-to-use Agent Skill at [`skills/locenvor/SKILL.md`](skills/locenvor/SKILL.md).

Copy the `skills\locenvor\` folder into your agent's skills directory (for example `%USERPROFILE%\.agents\skills\locenvor\`, `%USERPROFILE%\.gemini\config\skills\locenvor\`, or project-local `.agents\skills\locenvor\`) so your AI agent can run Locenvor's offline one-liner CLI directly.

## Uninstall

```powershell
locenvor --uninstall
```

Or from the cloned repo:

```powershell
python install.py --uninstall
```

This stops any running local server, removes the Start Menu shortcut, removes the `bin` folder from your user `PATH`, and deletes `%LOCALAPPDATA%\Locenvor\`.

## License

- **Locenvor:** GNU Affero General Public License v3.0 — see [LICENSE](LICENSE).
- **Bundled web fonts (`Montserrat`, `Inter`):** SIL Open Font License 1.1 — see `convertion-interface/local-website/static/fonts/`.
