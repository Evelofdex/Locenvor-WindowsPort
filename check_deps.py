#!/usr/bin/env python3
"""
Offline Document Converter - Windows Dependency Checker & Installer.

Uses only the Python standard library so it can run on a bare Windows system
before any third-party packages are installed.

State persistence:
- Checks ./config/core_state.json on every run.
- If missing: assumes first-time install (no dependencies fulfilled yet), runs a full
  checkup, and writes state into ./config/core_state.json.
- If present: continues checking as usual, updates newly installed packages, and sets
  first_setup_fulfilled = True once both first_time_install and package_fulfilled are True.
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

import win_env


# --- Terminal formatting helpers ---

win_env.enable_windows_ansi()
win_env.ensure_utf8_stdio()

USE_COLOR = bool(
    sys.stdout is not None
    and sys.stdout.isatty()
    and os.environ.get("NO_COLOR") is None
)


def color(text: str, code: str) -> str:
    if not USE_COLOR:
        return text
    return f"\033[{code}m{text}\033[0m"


def green(text: str) -> str:
    return color(text, "32")


def red(text: str) -> str:
    return color(text, "31")


def yellow(text: str) -> str:
    return color(text, "33")


def cyan(text: str) -> str:
    return color(text, "36")


def bold(text: str) -> str:
    return color(text, "1")


def dim(text: str) -> str:
    return color(text, "2")


# --- Data model ---

@dataclass
class Dependency:
    dep_id: str
    name: str
    category: str
    description: str
    check_fn: Callable[[], tuple[bool, str]]
    system_pkgs: dict[str, list[str]] = field(default_factory=dict)
    pip_pkg: str | None = None


@dataclass
class CheckResult:
    dep: Dependency
    available: bool
    detail: str


# --- Paths & caches ---

PROJECT_ROOT = Path(__file__).resolve().parent
CONFIG_DIR = PROJECT_ROOT / "config"
STATE_FILE = CONFIG_DIR / "core_state.json"
LOGS_DIR = PROJECT_ROOT / "logs"
DEPS_LOG_FILE = LOGS_DIR / "dependecies_logs.txt"
VENV_DIR = PROJECT_ROOT / ".venv"
VENV_PYTHON = win_env.venv_python(PROJECT_ROOT)

_FONT_FAMILIES_CACHE: set[str] | None = None
_VENV_MODULES_CACHE: dict[str, bool] = {}


def reset_check_caches() -> None:
    global _FONT_FAMILIES_CACHE
    _FONT_FAMILIES_CACHE = None
    _VENV_MODULES_CACHE.clear()
    win_env.inject_external_tools_to_path()


# --- Environment helpers ---

def detect_package_manager() -> str | None:
    for mgr in ("winget", "choco", "scoop"):
        if shutil.which(mgr):
            return mgr
    local_app = os.environ.get("LOCALAPPDATA", "").strip()
    if local_app:
        winget_app = Path(local_app) / "Microsoft" / "WindowsApps" / "winget.exe"
        if winget_app.is_file():
            return "winget"
    return None


def get_installed_font_families() -> set[str]:
    global _FONT_FAMILIES_CACHE
    if _FONT_FAMILIES_CACHE is not None:
        return _FONT_FAMILIES_CACHE

    families = win_env.get_windows_font_names()
    _FONT_FAMILIES_CACHE = families
    return families


def check_python_runtime() -> tuple[bool, str]:
    v = sys.version_info
    ver_str = f"Python {v.major}.{v.minor}.{v.micro}"
    has_venv = importlib.util.find_spec("venv") is not None
    if v < (3, 11):
        return False, f"{ver_str} (requires Python 3.11+)"
    if not has_venv and not shutil.which("uv"):
        return False, f"{ver_str} (missing 'venv' module)"
    if v >= (3, 14):
        return True, f"{ver_str} (note: 3.11-3.13 recommended for binary wheels)"
    return True, ver_str


def check_tool(
    finder_fn: Callable[[], str | None],
    label: str,
    version_args: list[str] | None = None,
) -> Callable[[], tuple[bool, str]]:
    def _check() -> tuple[bool, str]:
        path = finder_fn()
        if path:
            if version_args:
                try:
                    proc = subprocess.run(
                        [path, *version_args],
                        capture_output=True,
                        text=True,
                        check=False,
                        timeout=8,
                        **win_env.no_window_kwargs(),
                    )
                    first_line = (proc.stdout or proc.stderr).strip().splitlines()
                    if first_line:
                        return True, f"{path} ({first_line[0][:55]})"
                except (OSError, subprocess.TimeoutExpired):
                    pass
            return True, path
        return False, f"{label} not found"

    return _check


def check_tesseract_eng() -> tuple[bool, str]:
    tess = win_env.find_tesseract()
    if not tess:
        return False, "tesseract binary not installed"
    try:
        proc = subprocess.run(
            [tess, "--list-langs"],
            capture_output=True,
            text=True,
            check=False,
            timeout=8,
            **win_env.no_window_kwargs(),
        )
        langs = {
            line.strip()
            for line in (proc.stdout + "\n" + proc.stderr).splitlines()
            if line.strip() and not line.lower().startswith("list of available")
        }
        if "eng" in langs:
            return True, f"eng available ({len(langs)} lang(s) total)"
        return False, "tesseract found, but 'eng' traineddata missing"
    except (OSError, subprocess.TimeoutExpired):
        return False, "failed to query tesseract languages"


def check_windows_core_fonts() -> tuple[bool, str]:
    families = get_installed_font_families()
    required = (("arial", "Arial"), ("times new roman", "Times New Roman"), ("segoe ui", "Segoe UI"))
    present: list[str] = []
    missing: list[str] = []
    for needle, display in required:
        if any(needle in fam for fam in families):
            present.append(display)
        else:
            missing.append(display)
    if os.name != "nt" and not families:
        return False, "Windows system fonts unavailable on non-Windows host"
    if present:
        if not missing:
            return True, f"Windows system fonts available ({', '.join(present)})"
        return True, f"found {', '.join(present)} (missing: {', '.join(missing)})"
    return False, f"expected built-in Windows fonts missing ({', '.join(missing)})"


def _module_in_venv(module_name: str) -> bool:
    if not VENV_PYTHON.is_file():
        return False
    if module_name in _VENV_MODULES_CACHE:
        return _VENV_MODULES_CACHE[module_name]
    try:
        proc = subprocess.run(
            [
                str(VENV_PYTHON),
                "-c",
                f"import importlib.util, sys\n"
                f"try:\n"
                f"    found = importlib.util.find_spec({module_name!r}) is not None\n"
                f"except ModuleNotFoundError:\n"
                f"    found = False\n"
                f"sys.exit(0 if found else 1)",
            ],
            capture_output=True,
            check=False,
            timeout=5,
            **win_env.no_window_kwargs(),
        )
        found = proc.returncode == 0
    except (OSError, subprocess.TimeoutExpired):
        found = False
    _VENV_MODULES_CACHE[module_name] = found
    return found


def check_python_module(module_name: str) -> Callable[[], tuple[bool, str]]:
    def _check() -> tuple[bool, str]:
        if VENV_PYTHON.is_file():
            if _module_in_venv(module_name):
                return True, "installed in .venv"
            return False, f"module '{module_name}' not found in .venv"
        try:
            found = importlib.util.find_spec(module_name) is not None
        except (ModuleNotFoundError, ValueError):
            found = False
        if found:
            return True, "installed in current Python"
        return False, f"module '{module_name}' not found"

    return _check


# --- State file helpers (./config/core_state.json) ---

def make_initial_state(deps: list[Dependency]) -> dict[str, Any]:
    """Default state assuming first-time install with no dependencies fulfilled yet."""
    return {
        "last_checked": None,
        "first_time_install": True,
        "package_fulfilled": False,
        "first_setup_fulfilled": False,
        "package_manager": detect_package_manager(),
        "venv_path": str(VENV_DIR),
        "summary": {
            "total": len(deps),
            "installed": 0,
            "missing": len(deps),
        },
        "installed": [],
        "missing": [d.dep_id for d in deps],
        "dependencies": {
            d.dep_id: {
                "name": d.name,
                "category": d.category,
                "installed": False,
                "detail": "not checked yet",
                "system_pkgs": d.system_pkgs,
                "pip_pkg": d.pip_pkg,
            }
            for d in deps
        },
    }


def load_previous_state(deps: list[Dependency]) -> tuple[bool, dict[str, Any]]:
    """
    Check if ./config/core_state.json exists.
    Returns (existed_and_valid, state_dict).
    """
    if not STATE_FILE.is_file():
        return False, make_initial_state(deps)

    try:
        data = json.loads(STATE_FILE.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("dependencies"), dict):
            return True, data
    except (OSError, json.JSONDecodeError):
        pass

    return False, make_initial_state(deps)


def save_state(
    results: list[CheckResult],
    pkg_mgr: str | None,
    prev_state: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Write the latest check results to ./config/core_state.json."""
    installed_ids = [r.dep.dep_id for r in results if r.available]
    missing_ids = [r.dep.dep_id for r in results if not r.available]
    package_fulfilled = len(missing_ids) == 0

    first_time_install = bool(
        prev_state.get("first_time_install", True) if prev_state else True
    )
    prev_first_setup = bool(
        prev_state.get("first_setup_fulfilled", False) if prev_state else False
    )
    first_setup_fulfilled = prev_first_setup or (
        first_time_install and package_fulfilled
    )

    state: dict[str, Any] = {
        "last_checked": datetime.now().astimezone().isoformat(timespec="seconds"),
        "first_time_install": first_time_install,
        "package_fulfilled": package_fulfilled,
        "first_setup_fulfilled": first_setup_fulfilled,
        "package_manager": pkg_mgr,
        "venv_path": str(VENV_DIR),
        "summary": {
            "total": len(results),
            "installed": len(installed_ids),
            "missing": len(missing_ids),
        },
        "installed": installed_ids,
        "missing": missing_ids,
        "dependencies": {
            r.dep.dep_id: {
                "name": r.dep.name,
                "category": r.dep.category,
                "installed": r.available,
                "detail": r.detail,
                "system_pkgs": r.dep.system_pkgs,
                "pip_pkg": r.dep.pip_pkg,
            }
            for r in results
        },
    }

    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(state, indent=2) + "\n", encoding="utf-8")
    return state


def diff_installed_changes(
    prev_state: dict[str, Any],
    results: list[CheckResult],
) -> tuple[list[str], list[str]]:
    """Return (newly_installed_names, newly_missing_names) compared to prev_state."""
    prev_deps = prev_state.get("dependencies", {})
    newly_installed: list[str] = []
    newly_missing: list[str] = []

    for r in results:
        was_installed = bool(prev_deps.get(r.dep.dep_id, {}).get("installed", False))
        if r.available and not was_installed:
            newly_installed.append(r.dep.name)
        elif not r.available and was_installed:
            newly_missing.append(r.dep.name)

    return newly_installed, newly_missing


def log_dependency_changes(
    source: str,
    newly_installed: list[str],
    newly_missing: list[str],
) -> None:
    """Append dependency additions/removals to ./logs/dependecies_logs.txt."""
    if not newly_installed and not newly_missing:
        return

    now = datetime.now()
    months = (
        "",
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    )
    date_tag = f"{now.year}:{months[now.month]}:{now.day:02d}"
    sections: list[str] = []

    if newly_installed:
        lines = ["Newly Installed last check:"]
        lines.extend(f"  + {name}" for name in newly_installed)
        sections.append("\n".join(lines))

    if newly_missing:
        lines = ["No Longer Available last check:"]
        lines.extend(f"  - {name}" for name in newly_missing)
        sections.append("\n".join(lines))

    entry = f"[{date_tag}] - {source}\n" + "\n\n".join(sections) + "\n\n"

    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    with DEPS_LOG_FILE.open("a", encoding="utf-8") as fh:
        fh.write(entry)


# --- Required dependency registry (Windows-native) ---

def build_dependencies() -> list[Dependency]:
    return [
        # 1. Runtime & Environment
        Dependency(
            dep_id="python_runtime",
            name="Python 3.11+ & venv",
            category="Runtime & Environment",
            description="Python runtime with virtual environment support",
            check_fn=check_python_runtime,
            system_pkgs={
                "winget": ["Python.Python.3.12"],
                "choco": ["python312"],
                "scoop": ["python"],
            },
        ),
        # 2. External Windows Programs
        Dependency(
            dep_id="libreoffice",
            name="LibreOffice (soffice)",
            category="External Windows Programs",
            description="Office (DOCX/XLSX/PPTX/DOC/XLS/PPT) -> PDF & format normalization",
            check_fn=check_tool(win_env.find_libreoffice, "LibreOffice (soffice)", ["--version"]),
            system_pkgs={
                "winget": ["TheDocumentFoundation.LibreOffice"],
                "choco": ["libreoffice-fresh"],
                "scoop": ["extras/libreoffice"],
            },
        ),
        Dependency(
            dep_id="tesseract",
            name="Tesseract OCR",
            category="External Windows Programs",
            description="Offline OCR engine for scanned PDFs & images",
            check_fn=check_tool(win_env.find_tesseract, "Tesseract OCR", ["--version"]),
            system_pkgs={
                "winget": ["UB-Mannheim.TesseractOCR"],
                "choco": ["tesseract"],
                "scoop": ["tesseract"],
            },
        ),
        Dependency(
            dep_id="tesseract_eng",
            name="Tesseract English Data",
            category="External Windows Programs",
            description="English traineddata model for Tesseract OCR",
            check_fn=check_tesseract_eng,
            system_pkgs={
                "winget": ["UB-Mannheim.TesseractOCR"],
                "choco": ["tesseract"],
                "scoop": ["tesseract"],
            },
        ),
        Dependency(
            dep_id="ghostscript",
            name="Ghostscript (gswin64c)",
            category="External Windows Programs",
            description="PDF compression presets & optimization (also used by ocrmypdf)",
            check_fn=check_tool(win_env.find_ghostscript, "Ghostscript (gswin64c)", ["--version"]),
            system_pkgs={
                "choco": ["ghostscript"],
                "scoop": ["ghostscript"],
            },
        ),
        # 3. Windows System Fonts
        Dependency(
            dep_id="windows_core_fonts",
            name="Windows Core Fonts",
            category="Windows System Fonts",
            description="Built-in Arial, Times New Roman, and Segoe UI system fonts",
            check_fn=check_windows_core_fonts,
        ),
        # 4. Python Libraries (All Required)
        Dependency(
            dep_id="pymupdf",
            name="pymupdf (fitz)",
            category="Python Libraries",
            description="PDF -> Images, PDF extraction & merge/split/rotate",
            check_fn=check_python_module("fitz"),
            pip_pkg="pymupdf",
        ),
        Dependency(
            dep_id="pillow",
            name="pillow (PIL)",
            category="Python Libraries",
            description="Image <-> Image conversion, resize & color normalization",
            check_fn=check_python_module("PIL"),
            pip_pkg="pillow",
        ),
        Dependency(
            dep_id="img2pdf",
            name="img2pdf",
            category="Python Libraries",
            description="Lossless Images -> PDF wrapping without JPEG re-encoding",
            check_fn=check_python_module("img2pdf"),
            pip_pkg="img2pdf",
        ),
        Dependency(
            dep_id="pdf2docx",
            name="pdf2docx",
            category="Python Libraries",
            description="Digital PDF -> DOCX layout reconstruction",
            check_fn=check_python_module("pdf2docx"),
            pip_pkg="pdf2docx",
        ),
        Dependency(
            dep_id="python_docx",
            name="python-docx",
            category="Python Libraries",
            description="Read & generate .docx files",
            check_fn=check_python_module("docx"),
            pip_pkg="python-docx",
        ),
        Dependency(
            dep_id="openpyxl",
            name="openpyxl",
            category="Python Libraries",
            description="Read & generate .xlsx files",
            check_fn=check_python_module("openpyxl"),
            pip_pkg="openpyxl",
        ),
        Dependency(
            dep_id="python_pptx",
            name="python-pptx",
            category="Python Libraries",
            description="Read & generate .pptx files",
            check_fn=check_python_module("pptx"),
            pip_pkg="python-pptx",
        ),
        Dependency(
            dep_id="pdfplumber",
            name="pdfplumber",
            category="Python Libraries",
            description="Structured table extraction for digital PDF -> XLSX",
            check_fn=check_python_module("pdfplumber"),
            pip_pkg="pdfplumber",
        ),
        Dependency(
            dep_id="pikepdf",
            name="pikepdf",
            category="Python Libraries",
            description="qpdf-backed PDF compression, encryption & metadata editing",
            check_fn=check_python_module("pikepdf"),
            pip_pkg="pikepdf",
        ),
        Dependency(
            dep_id="pytesseract",
            name="pytesseract",
            category="Python Libraries",
            description="Python interface to Tesseract OCR (Images/PDF -> text/DOCX)",
            check_fn=check_python_module("pytesseract"),
            pip_pkg="pytesseract",
        ),
        Dependency(
            dep_id="ocrmypdf",
            name="ocrmypdf",
            category="Python Libraries",
            description="Turns scanned image-only PDFs into searchable PDFs",
            check_fn=check_python_module("ocrmypdf"),
            pip_pkg="ocrmypdf",
        ),
        Dependency(
            dep_id="img2table",
            name="img2table",
            category="Python Libraries",
            description="Table/grid detection in images & scanned PDFs -> XLSX",
            check_fn=check_python_module("img2table"),
            pip_pkg="img2table",
        ),
        Dependency(
            dep_id="rapidocr_onnxruntime",
            name="rapidocr-onnxruntime",
            category="Python Libraries",
            description="Offline ONNX OCR engine (bundled models) for inverted headers, watermarks & symbols",
            check_fn=check_python_module("rapidocr_onnxruntime"),
            pip_pkg="rapidocr-onnxruntime",
        ),
        Dependency(
            dep_id="pymupdf_layout",
            name="pymupdf-layout",
            category="Python Libraries",
            description="Offline ONNX document layout & table grid ML models for PDF -> DOCX",
            check_fn=check_python_module("pymupdf.layout"),
            pip_pkg="pymupdf-layout",
        ),
        Dependency(
            dep_id="pymupdf4llm",
            name="pymupdf4llm",
            category="Python Libraries",
            description="Structured layout JSON bridge for PyMuPDF + ONNX ML pipeline",
            check_fn=check_python_module("pymupdf4llm"),
            pip_pkg="pymupdf4llm",
        ),
        Dependency(
            dep_id="flask",
            name="flask",
            category="Python Libraries",
            description="Local web server for browser-based UI (localhost:3000)",
            check_fn=check_python_module("flask"),
            pip_pkg="flask",
        ),
    ]


# --- Interactive live checking ---

def run_checks(deps: list[Dependency], delay: float) -> list[CheckResult]:
    reset_check_caches()
    results: list[CheckResult] = []
    current_category: str | None = None
    is_tty = sys.stdout.isatty()

    for dep in deps:
        if dep.category != current_category:
            current_category = dep.category
            print(bold(cyan(f"==> {current_category}")))

        checking_line = f"  [ .. ] Checking {dep.name}..."
        if is_tty:
            sys.stdout.write(checking_line)
            sys.stdout.flush()
        else:
            print(checking_line, flush=True)

        if delay > 0:
            time.sleep(delay)

        available, detail = dep.check_fn()
        results.append(CheckResult(dep=dep, available=available, detail=detail))

        badge = green("[ OK ]") if available else red("[MISS]")
        final_line = f"  {badge} {dep.name:<28} {dim(detail)}"
        if is_tty:
            sys.stdout.write(f"\r\033[K{final_line}\n")
        else:
            print(final_line)
        sys.stdout.flush()

    return results


# --- Build & execute installation plan ---

def _preferred_venv_python() -> str | None:
    """Prefer Python 3.11-3.13 when creating a new .venv on Python 3.14+ hosts."""
    if sys.version_info < (3, 14):
        return sys.executable
    py_launcher = shutil.which("py.exe") or shutil.which("py")
    if py_launcher:
        for ver in ("3.13", "3.12", "3.11"):
            try:
                proc = subprocess.run(
                    [py_launcher, f"-{ver}", "-c", "import sys; print(sys.executable)"],
                    capture_output=True,
                    text=True,
                    check=False,
                    timeout=5,
                    **win_env.no_window_kwargs(),
                )
                candidate = proc.stdout.strip().splitlines()[-1] if proc.stdout.strip() else ""
                if proc.returncode == 0 and candidate and Path(candidate).is_file():
                    return candidate
            except (OSError, subprocess.TimeoutExpired):
                continue
    for name in ("python3.13.exe", "python3.12.exe", "python3.11.exe", "python3.13", "python3.12", "python3.11"):
        found = shutil.which(name)
        if found:
            return found
    return None


def _winget_bin() -> str:
    found = shutil.which("winget")
    if found:
        return found
    local_app = os.environ.get("LOCALAPPDATA", "").strip()
    if local_app:
        winget_app = Path(local_app) / "Microsoft" / "WindowsApps" / "winget.exe"
        if winget_app.is_file():
            return str(winget_app)
    return "winget"


GHOSTSCRIPT_RELEASES_API = (
    "https://api.github.com/repos/ArtifexSoftware/ghostpdl-downloads/releases/latest"
)
GHOSTSCRIPT_RELEASES_PAGE = (
    "https://github.com/ArtifexSoftware/ghostpdl-downloads/releases"
)
_GS_INSTALLER_RE = re.compile(r"gs\d+w64\.exe", re.IGNORECASE)


def resolve_latest_ghostscript_installer_url(timeout: float = 15.0) -> tuple[str, str]:
    """Return (filename, download_url) for the latest 64-bit Windows Ghostscript installer."""
    req = urllib.request.Request(
        GHOSTSCRIPT_RELEASES_API,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": "Locenvor-Windows-Setup",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        data = json.loads(resp.read().decode("utf-8"))

    assets = data.get("assets") if isinstance(data, dict) else None
    if isinstance(assets, list):
        for asset in assets:
            if not isinstance(asset, dict):
                continue
            name = str(asset.get("name", ""))
            url = str(asset.get("browser_download_url", ""))
            if url and _GS_INSTALLER_RE.fullmatch(name):
                return name, url

    raise RuntimeError(
        "Could not find a 64-bit Windows Ghostscript installer (gs*w64.exe) "
        f"in the latest release at {GHOSTSCRIPT_RELEASES_PAGE}"
    )


def _ps_single_quote(value: str) -> str:
    """Safely wrap a string in PowerShell single quotes."""
    return "'" + value.replace("'", "''") + "'"


def _run_elevated_installer(installer_path: Path) -> int:
    """Launch a Windows installer with UAC elevation ('runas') and wait for completion."""
    resolved = installer_path.resolve()
    if os.name == "nt":
        ps_exe = shutil.which("powershell.exe") or shutil.which("powershell")
        if ps_exe:
            quoted = _ps_single_quote(str(resolved))
            ps_script = (
                "$ErrorActionPreference = 'Stop'; "
                f"$p = Start-Process -FilePath {quoted} -Verb RunAs -Wait -PassThru; "
                "exit $p.ExitCode"
            )
            proc = subprocess.run(
                [
                    ps_exe,
                    "-NoProfile",
                    "-NonInteractive",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-Command",
                    ps_script,
                ],
                capture_output=True,
                text=True,
                check=False,
                **win_env.no_window_kwargs(),
            )
            if proc.returncode != 0:
                err = (proc.stderr or proc.stdout).strip()
                if err:
                    print(
                        bold(red(f"Ghostscript installer failed or was cancelled: {err}")),
                        file=sys.stderr,
                    )
            return proc.returncode

        startfile = getattr(os, "startfile", None)
        if callable(startfile):
            try:
                startfile(str(resolved), "runas")
            except OSError as exc:
                print(
                    bold(red(f"Ghostscript installer failed or was cancelled: {exc}")),
                    file=sys.stderr,
                )
                return 1
            if sys.stdin is not None and sys.stdin.isatty():
                try:
                    input("Press Enter after completing the Ghostscript installer...")
                except (EOFError, KeyboardInterrupt):
                    pass
            return 0
        print(
            bold(red("Could not launch elevated installer (neither powershell.exe nor ShellExecute available).")),
            file=sys.stderr,
        )
        return 1

    return subprocess.run([str(resolved)], check=False).returncode


def _download_with_progress(resp: Any, dest_path: Path, chunk_size: int = 65536) -> None:
    """Stream an HTTP response to disk with an inline MB progress bar on TTY."""
    raw_len = resp.headers.get("Content-Length") if hasattr(resp, "headers") else None
    try:
        total = int(raw_len) if raw_len else 0
    except (TypeError, ValueError):
        total = 0

    is_tty = sys.stdout is not None and sys.stdout.isatty()
    downloaded = 0
    last_render = 0.0
    bar_width = 20

    with dest_path.open("wb") as fh:
        while True:
            chunk = resp.read(chunk_size)
            if not chunk:
                break
            fh.write(chunk)
            downloaded += len(chunk)
            if not is_tty:
                continue
            now = time.monotonic()
            if (now - last_render) < 0.1 and (total <= 0 or downloaded < total):
                continue
            last_render = now
            dl_mb = downloaded / (1024 * 1024)
            if total > 0:
                pct = min(100.0, (downloaded * 100.0) / total)
                filled = min(bar_width, int(bar_width * downloaded / total))
                bar = "#" * filled + "-" * (bar_width - filled)
                tot_mb = total / (1024 * 1024)
                sys.stdout.write(f"\r  [{bar}] {dl_mb:5.1f} / {tot_mb:5.1f} MB ({pct:3.0f}%)")
            else:
                sys.stdout.write(f"\r  Downloaded {dl_mb:5.1f} MB...")
            sys.stdout.flush()

    if is_tty:
        sys.stdout.write("\n")
        sys.stdout.flush()


def install_ghostscript_from_github() -> int:
    """Download and launch the official Artifex 64-bit Ghostscript setup wizard."""
    print(bold(cyan("Resolving latest official Ghostscript 64-bit installer...")))
    try:
        filename, download_url = resolve_latest_ghostscript_installer_url()
    except (OSError, urllib.error.URLError, json.JSONDecodeError, ValueError, RuntimeError) as exc:
        print(bold(red(f"Error resolving Ghostscript installer: {exc}")), file=sys.stderr)
        print(dim(f"Please install Ghostscript 64-bit manually from: {GHOSTSCRIPT_RELEASES_PAGE}"), file=sys.stderr)
        return 1

    # Prefer PROJECT_ROOT over %TEMP% so Microsoft Store Python's MSIX %TEMP%
    # virtualization does not hide the downloaded .exe from an elevated process.
    temp_base: str | None = None
    try:
        probe_dir = tempfile.TemporaryDirectory(
            prefix="locenvor_gs_", dir=str(PROJECT_ROOT), ignore_cleanup_errors=True
        )
        temp_base = str(PROJECT_ROOT)
        probe_dir.cleanup()
    except OSError:
        temp_base = None

    with tempfile.TemporaryDirectory(
        prefix="locenvor_gs_", dir=temp_base, ignore_cleanup_errors=True
    ) as td:
        installer_path = (Path(td) / filename).resolve()
        print(f"Downloading {filename}...")
        req = urllib.request.Request(
            download_url,
            headers={"User-Agent": "Locenvor-Windows-Setup"},
        )
        try:
            with urllib.request.urlopen(req, timeout=60.0) as resp:
                _download_with_progress(resp, installer_path)
        except (OSError, urllib.error.URLError) as exc:
            print(bold(red(f"Error downloading Ghostscript installer: {exc}")), file=sys.stderr)
            print(dim(f"Please download and install it manually from: {GHOSTSCRIPT_RELEASES_PAGE}"), file=sys.stderr)
            return 1

        print(bold("\nOpening the official Artifex Ghostscript 64-bit setup wizard..."))
        print(dim("  Please approve the Windows Administrator (UAC) prompt, then click Next -> I Agree -> Install -> Finish."))
        rc = _run_elevated_installer(installer_path)
        if rc != 0:
            print(dim(f"Please download and install Ghostscript 64-bit manually from: {GHOSTSCRIPT_RELEASES_PAGE}"), file=sys.stderr)
        return rc


def build_install_commands(
    missing: list[CheckResult],
    all_results: list[CheckResult],
    pkg_mgr: str | None,
) -> tuple[list[str], list[str], list[list[str]]]:
    """Return (system_packages, python_packages, shell_commands)."""
    sys_pkgs: list[str] = []
    mgr_pkgs: list[str] = []
    py_pkgs: list[str] = []
    gs_missing = False

    for item in missing:
        if item.dep.dep_id == "ghostscript":
            gs_missing = True
        if item.dep.system_pkgs and pkg_mgr and pkg_mgr in item.dep.system_pkgs:
            for pkg in item.dep.system_pkgs[pkg_mgr]:
                if pkg not in mgr_pkgs:
                    mgr_pkgs.append(pkg)
                if pkg not in sys_pkgs:
                    sys_pkgs.append(pkg)
        if item.dep.pip_pkg and item.dep.pip_pkg not in py_pkgs:
            py_pkgs.append(item.dep.pip_pkg)

    # When creating a brand-new isolated .venv, include all required Python deps
    # so .venv is self-contained even if some existed only in system Python.
    if py_pkgs and not VENV_PYTHON.is_file():
        for item in all_results:
            if item.dep.pip_pkg and item.dep.pip_pkg not in py_pkgs:
                py_pkgs.append(item.dep.pip_pkg)

    commands: list[list[str]] = []

    if mgr_pkgs and pkg_mgr:
        if pkg_mgr == "winget":
            winget_exe = _winget_bin()
            for pkg in mgr_pkgs:
                commands.append(
                    [
                        winget_exe,
                        "install",
                        "--id",
                        pkg,
                        "-e",
                        "--source",
                        "winget",
                        "--accept-package-agreements",
                        "--accept-source-agreements",
                    ]
                )
        elif pkg_mgr == "choco":
            commands.append(["choco", "install", "-y", *mgr_pkgs])
        elif pkg_mgr == "scoop":
            commands.append(["scoop", "install", *mgr_pkgs])

    # Ghostscript is not hosted in the official winget repository (interactive-only installer),
    # so download and launch Artifex's official 64-bit Windows release installer when not using choco/scoop.
    if gs_missing and pkg_mgr not in {"choco", "scoop"}:
        sys_pkgs.append("Ghostscript 64-bit (official Artifex installer)")
        commands.append([sys.executable, str(Path(__file__).resolve()), "--install-ghostscript"])

    if py_pkgs:
        uv_bin = shutil.which("uv")
        venv_py = _preferred_venv_python() if not VENV_PYTHON.is_file() else None
        if uv_bin:
            if not VENV_PYTHON.is_file():
                commands.append([uv_bin, "venv", "--python", venv_py or "3.12", str(VENV_DIR)])
            commands.append(
                [uv_bin, "pip", "install", "--python", str(VENV_PYTHON), *py_pkgs]
            )
        else:
            if not VENV_PYTHON.is_file():
                commands.append([venv_py or sys.executable, "-m", "venv", str(VENV_DIR)])
            commands.append([str(VENV_PYTHON), "-m", "pip", "install", *py_pkgs])

    return sys_pkgs, py_pkgs, commands


# Benign Windows / MSI / winget exit codes (signed & unsigned 32-bit representations):
# - 3010: ERROR_SUCCESS_REBOOT_REQUIRED (common after LibreOffice / VCRedist install)
# - 1641: ERROR_SUCCESS_REBOOT_INITIATED
# - 0x8A15002B (-1978335189 / 2316632107): winget already installed / no applicable upgrade
# - 0x8A150061 (-1978335135 / 2316632161): winget package already installed
# - 0x8A15002C (-1978335188 / 2316632108): winget reboot required
# - 0x8A150055 (-1978335147 / 2316632149): winget reboot required for install
_BENIGN_WINDOWS_INSTALL_CODES = {
    3010,
    1641,
    -1978335189,
    2316632107,
    -1978335135,
    2316632161,
    -1978335188,
    2316632108,
    -1978335147,
    2316632149,
}

_REBOOT_RECOMMENDED_CODES = {
    3010,
    1641,
    -1978335188,
    2316632108,
    -1978335147,
    2316632149,
}


def _is_winget_cmd(cmd: list[str]) -> bool:
    return bool(cmd) and Path(cmd[0]).stem.lower() == "winget"


def _is_system_installer_cmd(cmd: list[str]) -> bool:
    if not cmd:
        return False
    stem = Path(cmd[0]).stem.lower()
    if stem in {"winget", "choco", "scoop"}:
        return True
    return "--install-ghostscript" in cmd


def _is_venv_create_cmd(cmd: list[str]) -> bool:
    if len(cmd) >= 3 and cmd[1:3] == ["-m", "venv"]:
        return True
    if len(cmd) >= 2 and Path(cmd[0]).stem.lower() == "uv" and cmd[1] == "venv":
        return True
    return False


def _is_venv_pip_cmd(cmd: list[str]) -> bool:
    if len(cmd) >= 3 and cmd[1:3] == ["-m", "pip"]:
        return True
    if len(cmd) >= 3 and Path(cmd[0]).stem.lower() == "uv" and cmd[1:3] == ["pip", "install"]:
        return True
    return False


def _command_target_installed(cmd: list[str]) -> bool:
    """Return True if the external program targeted by cmd is already present on disk."""
    win_env.inject_external_tools_to_path()
    if "TheDocumentFoundation.LibreOffice" in cmd:
        return bool(win_env.find_libreoffice())
    if "UB-Mannheim.TesseractOCR" in cmd:
        return bool(win_env.find_tesseract())
    if "--install-ghostscript" in cmd:
        return bool(win_env.find_ghostscript())
    return False


def _describe_benign_code(code: int) -> str:
    if code in _REBOOT_RECOMMENDED_CODES:
        return f"exit code {code}: installed successfully, reboot recommended later"
    return f"exit code {code}: package already installed"


def _print_manual_windows_downloads() -> None:
    print(dim("\n  Manual download links:"))
    print(dim("    - LibreOffice:    https://www.libreoffice.org/download/"))
    print(dim("    - Tesseract OCR:  https://github.com/UB-Mannheim/tesseract/wiki"))
    print(dim(f"    - Ghostscript:    {GHOSTSCRIPT_RELEASES_PAGE}"))


def execute_install_prompt(
    missing: list[CheckResult],
    all_results: list[CheckResult],
    pkg_mgr: str | None,
    deps: list[Dependency],
    current_state: dict[str, Any],
    delay: float = 0.15,
) -> tuple[int, dict[str, Any]]:
    """Display missing packages/commands, prompt user, install, re-check, and persist state."""
    sys_pkgs, py_pkgs, commands = build_install_commands(missing, all_results, pkg_mgr)

    print(bold("\nPackages Needed to Install:"))
    sys_label = f"System ({pkg_mgr or 'unknown'})"
    py_label = "Python (.venv)" if VENV_PYTHON.is_file() else "Python (new .venv)"
    if sys_pkgs:
        print(f"  {sys_label:<20}: {', '.join(sys_pkgs)}")
    elif any(r.dep.system_pkgs for r in missing) and not pkg_mgr:
        print(red("  System              : No supported Windows package manager (winget/choco/scoop) detected."))
        _print_manual_windows_downloads()
    if py_pkgs:
        print(f"  {py_label:<20}: {', '.join(py_pkgs)}")

    if not commands:
        return 1, current_state

    print(bold("\nCommands to run:"))
    for cmd in commands:
        print(f"  > {' '.join(cmd)}")

    print()
    try:
        answer = input(bold("Install the missing packages now? [y/N]: ")).strip().lower()
    except (EOFError, KeyboardInterrupt):
        print("\nCancelled.")
        return 1, current_state

    if answer not in {"y", "yes"}:
        print("Installation skipped.")
        return 1, current_state

    print()
    had_failures = False
    venv_failed = False
    for idx, cmd in enumerate(commands):
        if venv_failed and _is_venv_pip_cmd(cmd):
            print(yellow("  Skipping .venv pip install because .venv creation failed."))
            continue

        print(bold(cyan(f">>> Running: {' '.join(cmd)}")))
        proc = subprocess.run(cmd, check=False)
        rc = proc.returncode
        is_sys = _is_system_installer_cmd(cmd)
        is_winget = _is_winget_cmd(cmd)
        succeeded = rc == 0

        if not succeeded and is_sys:
            if rc in _BENIGN_WINDOWS_INSTALL_CODES:
                print(dim(f"  ({_describe_benign_code(rc)} — continuing)"))
                succeeded = True
            elif _command_target_installed(cmd):
                print(dim(f"  (exit code {rc}, but tool verified installed on disk — continuing)"))
                succeeded = True

        if not succeeded and is_winget:
            print(yellow(f"  winget returned exit code {rc}. Waiting 3s for installer lock/network to clear and retrying once..."))
            time.sleep(3.0)
            proc = subprocess.run(cmd, check=False)
            rc = proc.returncode
            if rc == 0:
                succeeded = True
            elif rc in _BENIGN_WINDOWS_INSTALL_CODES:
                print(dim(f"  ({_describe_benign_code(rc)} — continuing)"))
                succeeded = True
            elif _command_target_installed(cmd):
                print(dim(f"  (exit code {rc}, but tool verified installed on disk — continuing)"))
                succeeded = True

        if not succeeded:
            had_failures = True
            if _is_venv_create_cmd(cmd):
                venv_failed = True
            print(bold(red(f"  WARNING: Command failed with exit code {rc}. Continuing with remaining packages...")))

        if is_sys and (idx + 1) < len(commands) and _is_system_installer_cmd(commands[idx + 1]):
            time.sleep(2.0)

    print(bold("\nRe-checking dependencies after installation...\n"))
    win_env.inject_external_tools_to_path()
    reset_check_caches()
    post_results = run_checks(deps, delay=delay)
    post_installed, post_missing = diff_installed_changes(current_state, post_results)
    log_dependency_changes("check_deps.py", post_installed, post_missing)
    post_state = save_state(post_results, pkg_mgr, prev_state=current_state)

    if post_state["package_fulfilled"]:
        return 0, post_state

    still_missing = [r.dep.name for r in post_results if not r.available]
    print(bold(yellow("\nStill missing after setup:")))
    for name in still_missing:
        print(f"  - {name}")
    if had_failures:
        print(dim("\nTip: Re-run Locenvor once any pending Windows restart or installer finishes."))
    return 1, post_state


def print_summary_and_prompt(
    deps: list[Dependency],
    results: list[CheckResult],
    state_existed: bool,
    prev_state: dict[str, Any],
    delay: float,
) -> int:
    pkg_mgr = detect_package_manager()
    newly_installed, newly_missing = diff_installed_changes(prev_state, results)
    current_state = save_state(results, pkg_mgr, prev_state=prev_state)

    missing = [r for r in results if not r.available]

    if state_existed:
        log_dependency_changes("check_deps.py", newly_installed, newly_missing)

    if not missing:
        print(bold(green("\nRESULT: All dependencies are fulfilled")))
        return 0

    print(bold(red("\nRESULT: NOT all dependencies are fulfilled yet.")))
    exit_code, _ = execute_install_prompt(
        missing=missing,
        all_results=results,
        pkg_mgr=pkg_mgr,
        deps=deps,
        current_state=current_state,
        delay=delay,
    )
    return exit_code


def run_interactive_setup(delay: float = 0.15) -> tuple[int, dict[str, Any]]:
    """Run the full interactive dependency check/setup and return (exit_code, latest_state)."""
    deps = build_dependencies()

    print(bold("\nOffline Document Converter — Dependency Check"))
    state_existed, prev_state = load_previous_state(deps)

    results = run_checks(deps, delay=delay)
    exit_code = print_summary_and_prompt(
        deps=deps,
        results=results,
        state_existed=state_existed,
        prev_state=prev_state,
        delay=delay,
    )
    _, latest_state = load_previous_state(deps)
    return exit_code, latest_state


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Dependency check script for Offline Document Converter."
    )
    parser.add_argument(
        "--install-ghostscript",
        action="store_true",
        help="Download and launch the official Artifex 64-bit Windows Ghostscript installer.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if args.install_ghostscript:
        return install_ghostscript_from_github()
    exit_code, _ = run_interactive_setup()
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
