![Locenvor — Offline, Local, Private Document Converter](assets/readme/locenvor-banner.png)

Locenvor's official windows port, A 100% offline, local **Windows** document converter

And the most important thing, it is free and private, meaning no files ever leave your machine or get read by anyone else.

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

The *ML Hybrid* engine uses a lightweight offline ML (Machine Learning) layout model alongside PyMuPDF for higher-accuracy conversion of complex, multi-column, or academic PDFs

## Requirements (Windows 10 / 11)

- **Python 3.11–3.13** (3.12 recommended for binary wheels; `setup.bat` can install Python 3.12 automatically via `winget` if missing).
- External tools (**LibreOffice**, **Tesseract OCR**, **Ghostscript**) and Python packages are checked and installed automatically into a local `.venv` on first run via **`winget`** (also supports `choco` and `scoop`, or manual links if none is found).

Windows already includes the core fonts (`Arial`, `Times New Roman`, `Calibri`, `Cambria`, `Segoe UI`), so no extra font packages are needed.

## How to Install

1. Clone or download this repository (**Code → Download ZIP**). If you downloaded the ZIP, **extract it first** before opening the folder (it may be named `Locenvor-WindowsPort-main` instead of `Locenvor-WindowsPort`)

   ![Extracted Locenvor-WindowsPort-main folder](assets/readme/afterExtraction.jpeg)

2. Open the extracted folder and double-click `setup.bat`, then type **`y`** and press **Enter** when prompted

   ![Double-click setup.bat inside the extracted folder](assets/readme/setupBat-pointAt.png)

   ![Locenvor Setup prompt](assets/readme/setupBat.png)

3. After that, open the Windows search bar, search for "Locenvor", and click it
4. *(First run only)* A one-time setup window will appear to install LibreOffice, Tesseract OCR, Ghostscript, and Python packages — type **`y`** and press **Enter** to install them (Windows may show normal permission popups for those installers). After that, future launches open straight away with no setup window

   ![First-run dependency check window](assets/readme/openFirstTime-locenvor.png)

5. Your default browser pops out and opens `http://localhost:3000`, which is where you use Locenvor
6. Enjoy using Locenvor!


## Details on What It Does, Advanced users

`setup.bat` basically run `install.py` for you which it copies the application files into per-user Windows locations (no administrator required for copying):

- **App files:** `%LOCALAPPDATA%\Locenvor\`
- **CLI launcher:** `%LOCALAPPDATA%\Locenvor\bin\locenvor.cmd` (added to your user `PATH`)
- **Start Menu / Windows Search shortcuts:** `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Locenvor\`
  - **Locenvor** (`locenvor.ico`)
  - **Uninstall Locenvor** (`uninstall.ico`)

### After installing, you can:
- **Launch from Windows Search:** Press **`Win`**, type **`Locenvor`**, and press **Enter** or just open it — Locenvor starts silently in the background and opens your default browser at `http://localhost:3000`. Which is where Locenvor should starts
- **Or launch within a terminal like a linux user(no youre not):**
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

Just double-click **`update.bat`** inside your `Locenvor-WindowsPort` folder:
- If you cloned with Git, `update.bat` pulls the latest changes (`git pull --ff-only`) and updates your installed files automatically.
- If you downloaded a ZIP from GitHub, extract the new ZIP and double-click `update.bat` (or `setup.bat`) inside the extracted folder.

Either way, `install.py` stops any running Locenvor server and replaces the app files, launcher, and Start Menu shortcut while **preserving** your existing `.venv\`, `config\`, and `logs\` so you don't need to reinstall dependencies or lose settings.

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

...Or just copy paste this prompt into your agent:
```text
I have installed Locenvor so refer to https://github.com/Evelofdex/Locenvor-WindowsPort.git and copy the skills/locenvor/ folder into your global skills directory so you can use Locenvor's offline CLI whenever I ask you to convert documents or images
```

### **Note:**
Locenvor's future update MIGHT have improvements, bug fixes, script changes, or even a new feature so, everytime you update Locenvor, tell your agent to check/update their SKILL about Locenvor

or just simply copy this prompt and paste it to them:
```text
I have updated Locenvor and I want you to see if theres any changes about the Locenvor's SKILL AI agent, so refer to https://github.com/Evelofdex/Locenvor-WindowsPort.git and then compare your current Locenvor SKILL with the newest one, if theres nothing new, tell me its all good nothing changed, but if something did change, then update your own Locenvor's SKILL with the newest one
```

## Uninstall

Not feeling like using Locenvor anymore? You can uninstall in either way:
- Press **`Win`**, search for **`Uninstall Locenvor`**, and click it (works even if you deleted the downloaded folder!), **or**
- Double-click **`uninstall.bat`** inside the `Locenvor-WindowsPort` folder.

Or, if you prefer the terminal:

```powershell
locenvor --uninstall
```

Or from the cloned/extracted repo folder:

```powershell
python install.py --uninstall
```

This stops any running local server, removes the Start Menu shortcut, removes the `bin` folder from your user `PATH`, and deletes `%LOCALAPPDATA%\Locenvor\` (including the local `.venv` Python libraries).

> **Note about external programs:** Uninstalling Locenvor **does not automatically uninstall the external Windows programs** installed during first-time setup. Because these external tools take up noticeably more disk space than the Python libraries, they will still remain on your PC until you remove them manually via **Settings → Apps → Installed apps** (or `winget uninstall`) if you no longer need them:
> - **LibreOffice** *(The Document Foundation)*
> - **Tesseract OCR** *(UB Mannheim / Tesseract-OCR)*
> - **Ghostscript** *(Artifex Software / GPL Ghostscript)*
> - *(Optional)* **Python 3.12** — only if `setup.bat` installed it for you and you don't use Python for anything else

## License

- **Locenvor:** GNU Affero General Public License v3.0 — see [LICENSE](LICENSE).
- **Bundled web fonts (`Montserrat`, `Inter`):** SIL Open Font License 1.1 — see `convertion-interface/local-website/static/fonts/`.
