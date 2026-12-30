#!/usr/bin/env python3
"""
Windows platform helpers and external tool discovery (stdlib-only).

Shared by core.py, install.py, check_deps.py, fast_checkDeps.py,
and the CLI/Web UI modules.
"""

from __future__ import annotations

import ctypes
import os
import shutil
import subprocess
import sys
import webbrowser
from pathlib import Path
from typing import Any

PROJECT_ROOT = Path(__file__).resolve().parent

CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
DETACHED_PROCESS = getattr(subprocess, "DETACHED_PROCESS", 0x00000008)
CREATE_NEW_PROCESS_GROUP = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
CREATE_NEW_CONSOLE = getattr(subprocess, "CREATE_NEW_CONSOLE", 0x00000010)


def venv_python(root: Path = PROJECT_ROOT) -> Path:
    """Return path to the project's virtual environment python.exe."""
    return root / ".venv" / "Scripts" / "python.exe"


def venv_pythonw(root: Path = PROJECT_ROOT) -> Path:
    """Return path to the project's virtual environment pythonw.exe."""
    return root / ".venv" / "Scripts" / "pythonw.exe"


def pythonw_for(python_exe: Path | str | None = None) -> str:
    """Return the windowless pythonw.exe sibling for a given python executable."""
    base = Path(python_exe) if python_exe is not None else Path(sys.executable)
    if base.name.lower() == "pythonw.exe" and base.is_file():
        return str(base)
    sibling = base.with_name("pythonw.exe")
    if sibling.is_file():
        return str(sibling)
    for candidate in ("pythonw.exe", "pyw.exe"):
        found = shutil.which(candidate)
        if found:
            return found
    return str(base)


def no_window_kwargs() -> dict[str, Any]:
    """Subprocess kwargs that hide console window flashes on Windows."""
    if os.name == "nt":
        return {"creationflags": CREATE_NO_WINDOW}
    return {}


def detached_kwargs() -> dict[str, Any]:
    """Subprocess kwargs to spawn a fully detached background process."""
    if os.name == "nt":
        return {
            "creationflags": (
                CREATE_NEW_PROCESS_GROUP | DETACHED_PROCESS | CREATE_NO_WINDOW
            )
        }
    return {"start_new_session": True}


def new_console_kwargs() -> dict[str, Any]:
    """Subprocess kwargs to spawn a new visible console window."""
    if os.name == "nt":
        return {"creationflags": CREATE_NEW_CONSOLE}
    return {}


def enable_windows_ansi() -> bool:
    """Enable ANSI/VT escape sequences on Windows console stdout/stderr."""
    if os.name != "nt":
        return False
    try:
        kernel32 = ctypes.windll.kernel32
        enable_vt = 0x0004
        enabled_any = False
        for std_handle_id in (-11, -12):  # STD_OUTPUT_HANDLE, STD_ERROR_HANDLE
            handle = kernel32.GetStdHandle(std_handle_id)
            if handle in (0, -1, None):
                continue
            mode = ctypes.c_uint32()
            if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
                if mode.value & enable_vt:
                    enabled_any = True
                elif kernel32.SetConsoleMode(handle, mode.value | enable_vt):
                    enabled_any = True
        return enabled_any
    except Exception:
        return False


def ensure_utf8_stdio() -> None:
    """Reconfigure stdout/stderr to UTF-8 safely (no-op under pythonw.exe)."""
    for stream in (sys.stdout, sys.stderr):
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except (OSError, ValueError, AttributeError):
                pass


def open_url(url: str) -> None:
    """Open a URL in the user's default browser without flashing a console."""
    try:
        startfile = getattr(os, "startfile", None)
        if os.name == "nt" and callable(startfile):
            startfile(url)
            return
    except OSError:
        pass
    try:
        webbrowser.open(url)
    except Exception:
        pass


def get_registry_path_entries() -> list[str]:
    """Read and expand system + user PATH entries from the Windows Registry."""
    if os.name != "nt":
        return []
    entries: list[str] = []
    try:
        import winreg
    except ImportError:
        return entries

    reg_targets = (
        (
            winreg.HKEY_LOCAL_MACHINE,
            r"SYSTEM\CurrentControlSet\Control\Session Manager\Environment",
        ),
        (winreg.HKEY_CURRENT_USER, r"Environment"),
    )
    for root_key, subkey in reg_targets:
        try:
            with winreg.OpenKey(root_key, subkey, 0, winreg.KEY_READ) as key:
                raw_val, _ = winreg.QueryValueEx(key, "Path")
        except OSError:
            continue
        if not isinstance(raw_val, str):
            continue
        expanded = os.path.expandvars(raw_val)
        for part in expanded.split(os.pathsep):
            cleaned = part.strip().strip('"')
            if cleaned:
                entries.append(cleaned)
    return entries


def _dedupe_path_entries(entries: list[str]) -> list[str]:
    seen: set[str] = set()
    unique: list[str] = []
    for raw in entries:
        cleaned = raw.strip().strip('"')
        if not cleaned:
            continue
        key = os.path.normcase(os.path.normpath(cleaned))
        if key not in seen:
            seen.add(key)
            unique.append(cleaned)
    return unique


def _combined_search_path() -> str:
    current = os.environ.get("PATH", "").split(os.pathsep)
    reg_entries = get_registry_path_entries()
    merged = _dedupe_path_entries([*current, *reg_entries])
    return os.pathsep.join(merged)


def _candidate_program_dirs() -> list[Path]:
    raw_dirs: list[str] = []
    for env_var in ("PROGRAMFILES", "PROGRAMFILES(X86)", "ProgramW6432"):
        val = os.environ.get(env_var, "").strip()
        if val:
            raw_dirs.append(val)

    local_app = os.environ.get("LOCALAPPDATA", "").strip()
    if local_app:
        raw_dirs.append(str(Path(local_app) / "Programs"))
        raw_dirs.append(local_app)

    prog_data = os.environ.get("PROGRAMDATA", "").strip()
    if prog_data:
        raw_dirs.append(prog_data)

    user_profile = os.environ.get("USERPROFILE", "").strip()
    if user_profile:
        raw_dirs.append(str(Path(user_profile) / "scoop" / "apps"))
        raw_dirs.append(str(Path(user_profile) / "scoop" / "shims"))

    seen: set[str] = set()
    dirs: list[Path] = []
    for raw in raw_dirs:
        p = Path(raw)
        key = os.path.normcase(os.path.normpath(str(p)))
        if key in seen:
            continue
        seen.add(key)
        try:
            if p.is_dir():
                dirs.append(p)
        except OSError:
            continue
    return dirs


def find_libreoffice() -> str | None:
    """Locate LibreOffice headless binary (preferring soffice.com on Windows)."""
    search_path = _combined_search_path()
    for name in ("soffice.com", "soffice.exe", "soffice"):
        found = shutil.which(name, path=search_path)
        if found:
            return found

    for base in _candidate_program_dirs():
        for rel in (
            Path("LibreOffice") / "program" / "soffice.com",
            Path("LibreOffice") / "program" / "soffice.exe",
            Path("libreoffice") / "current" / "LibreOffice" / "program" / "soffice.com",
            Path("libreoffice") / "current" / "LibreOffice" / "program" / "soffice.exe",
        ):
            candidate = base / rel
            if candidate.is_file():
                return str(candidate)
    return None


def find_tesseract() -> str | None:
    """Locate Tesseract OCR binary on Windows."""
    search_path = _combined_search_path()
    for name in ("tesseract.exe", "tesseract"):
        found = shutil.which(name, path=search_path)
        if found:
            return found

    for base in _candidate_program_dirs():
        for rel in (
            Path("Tesseract-OCR") / "tesseract.exe",
            Path("tesseract") / "current" / "tesseract.exe",
        ):
            candidate = base / rel
            if candidate.is_file():
                return str(candidate)
    return None


def find_ghostscript() -> str | None:
    """Locate Ghostscript console binary (gswin64c.exe / gswin32c.exe)."""
    search_path = _combined_search_path()
    for name in ("gswin64c.exe", "gswin32c.exe", "gs.exe", "gs"):
        found = shutil.which(name, path=search_path)
        if found:
            return found

    candidates: list[Path] = []
    for base in _candidate_program_dirs():
        gs_root = base / "gs"
        if gs_root.is_dir():
            for exe_name in ("gswin64c.exe", "gswin32c.exe"):
                candidates.extend(sorted(gs_root.glob(f"gs*/bin/{exe_name}"), reverse=True))
        scoop_gs = base / "ghostscript" / "current" / "bin"
        if scoop_gs.is_dir():
            for exe_name in ("gswin64c.exe", "gswin32c.exe"):
                cand = scoop_gs / exe_name
                if cand.is_file():
                    candidates.append(cand)

    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    return None


def inject_external_tools_to_path() -> dict[str, str | None]:
    """
    Merge registry PATH and prepend directories of discovered external tools
    (LibreOffice, Tesseract, Ghostscript) to os.environ["PATH"].
    """
    tools = {
        "libreoffice": find_libreoffice(),
        "tesseract": find_tesseract(),
        "ghostscript": find_ghostscript(),
    }

    prepend_dirs: list[str] = []
    for tool_path in tools.values():
        if tool_path:
            parent = str(Path(tool_path).parent)
            if parent:
                prepend_dirs.append(parent)

    current_entries = os.environ.get("PATH", "").split(os.pathsep)
    reg_entries = get_registry_path_entries()
    merged = _dedupe_path_entries([*prepend_dirs, *current_entries, *reg_entries])
    os.environ["PATH"] = os.pathsep.join(merged)
    return tools


def _clean_windows_font_name(raw_name: str) -> str:
    lowered = raw_name.strip().lower()
    for suffix in (" (truetype)", " (opentype)", " (all res)", " (vga res)"):
        if lowered.endswith(suffix):
            lowered = lowered[: -len(suffix)].strip()
    return lowered


def get_windows_font_names() -> set[str]:
    """Return lowercased installed Windows font names from registry and font folders."""
    names: set[str] = set()

    if os.name == "nt":
        try:
            import winreg

            reg_targets = (
                (
                    winreg.HKEY_LOCAL_MACHINE,
                    r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts",
                ),
                (
                    winreg.HKEY_CURRENT_USER,
                    r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts",
                ),
            )
            for root_key, subkey in reg_targets:
                try:
                    with winreg.OpenKey(root_key, subkey, 0, winreg.KEY_READ) as key:
                        index = 0
                        while True:
                            try:
                                val_name, _, _ = winreg.EnumValue(key, index)
                            except OSError:
                                break
                            index += 1
                            cleaned = _clean_windows_font_name(val_name)
                            if cleaned:
                                names.add(cleaned)
                except OSError:
                    continue
        except ImportError:
            pass

    font_dirs: list[Path] = []
    windir = os.environ.get("WINDIR") or os.environ.get("SystemRoot")
    if windir:
        font_dirs.append(Path(windir) / "Fonts")
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        font_dirs.append(Path(local_app) / "Microsoft" / "Windows" / "Fonts")

    for font_dir in font_dirs:
        if font_dir.is_dir():
            try:
                for p in font_dir.iterdir():
                    if p.suffix.lower() in {".ttf", ".otf", ".ttc"}:
                        names.add(p.stem.lower())
            except OSError:
                continue

    return names
