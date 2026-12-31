#!/usr/bin/env python3
"""
Locenvor - Windows User Installer / Updater / Uninstaller (stdlib-only).

Copies the application files into %LOCALAPPDATA%\\Locenvor\\, creates a CLI
launcher at %LOCALAPPDATA%\\Locenvor\\bin\\locenvor.cmd (added to user PATH),
and creates a Start Menu / Windows Search shortcut at
%APPDATA%\\Microsoft\\Windows\\Start Menu\\Programs\\Locenvor.lnk.

Preserves existing .venv\\, config\\, and logs\\ when updating an existing install.
"""

from __future__ import annotations

import argparse
import ctypes
import json
import os
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

import win_env

win_env.enable_windows_ansi()
win_env.ensure_utf8_stdio()

SOURCE_DIR = Path(__file__).resolve().parent
APP_NAME = "locenvor"
DISPLAY_NAME = "Locenvor"
COPY_FILES = (
    "core.py",
    "win_env.py",
    "check_deps.py",
    "fast_checkDeps.py",
    "install.py",
    "LICENSE",
)
COPY_DIRS = ("convertion-interface",)
APP_ICON_REL_PATH = Path("assets") / "locenvor.ico"
UNINSTALL_ICON_REL_PATH = Path("assets") / "uninstall.ico"
IGNORE_PATTERNS = shutil.ignore_patterns("__pycache__", "*.pyc", "*.pyo", ".DS_Store", "Thumbs.db")


def default_install_dir() -> Path:
    override = os.environ.get("LOCENVOR_INSTALL_DIR", "").strip()
    if override:
        return Path(override).expanduser()
    local_app = os.environ.get("LOCALAPPDATA", "").strip()
    base = Path(local_app) if local_app else (Path.home() / "AppData" / "Local")
    return base / DISPLAY_NAME


def default_bin_dir() -> Path:
    override = os.environ.get("LOCENVOR_BIN_DIR", "").strip()
    if override:
        return Path(override).expanduser()
    return default_install_dir() / "bin"


def default_start_menu_dir() -> Path:
    override = os.environ.get("LOCENVOR_START_MENU_DIR", "").strip()
    if override:
        return Path(override).expanduser()
    app_data = os.environ.get("APPDATA", "").strip()
    base = Path(app_data) if app_data else (Path.home() / "AppData" / "Roaming")
    return base / "Microsoft" / "Windows" / "Start Menu" / "Programs"


def _confirm(prompt: str, default_yes: bool = True) -> bool:
    if sys.stdin is None or not sys.stdin.isatty():
        return default_yes
    suffix = "[Y/n]" if default_yes else "[y/N]"
    try:
        answer = input(f"{prompt} {suffix}: ").strip().lower()
    except (EOFError, KeyboardInterrupt):
        print()
        return False
    if not answer:
        return default_yes
    return answer in {"y", "yes"}


def _norm_dir(path: str | Path) -> str:
    return os.path.normcase(os.path.normpath(os.path.expandvars(str(path).strip().strip('"'))))


def _path_contains(directory: Path) -> bool:
    target = _norm_dir(directory)
    raw_path = os.environ.get("PATH", "")
    for entry in raw_path.split(os.pathsep):
        if entry.strip() and _norm_dir(entry) == target:
            return True
    return False


def _broadcast_env_change() -> None:
    if os.name != "nt":
        return
    try:
        hwnd_broadcast = 0xFFFF
        wm_settingchange = 0x001A
        smto_abortifhung = 0x0002
        result = ctypes.c_size_t(0)
        ctypes.windll.user32.SendMessageTimeoutW(
            hwnd_broadcast,
            wm_settingchange,
            0,
            "Environment",
            smto_abortifhung,
            5000,
            ctypes.byref(result),
        )
    except Exception:
        pass


def _add_to_user_path(bin_dir: Path) -> tuple[bool, bool]:
    """
    Add bin_dir to HKCU\\Environment\\Path on Windows.
    Returns (modified_registry, already_present_in_registry).
    """
    if os.name != "nt":
        return False, False
    try:
        import winreg
    except ImportError:
        return False, False

    target_norm = _norm_dir(bin_dir)
    bin_str = str(bin_dir)
    try:
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Environment",
            0,
            winreg.KEY_READ | winreg.KEY_SET_VALUE,
        ) as key:
            try:
                raw_val, reg_type = winreg.QueryValueEx(key, "Path")
            except FileNotFoundError:
                raw_val, reg_type = "", winreg.REG_EXPAND_SZ

            entries = [e.strip() for e in str(raw_val).split(";") if e.strip()]
            if any(_norm_dir(e) == target_norm for e in entries):
                return False, True

            entries.append(bin_str)
            new_val = ";".join(entries)
            save_type = reg_type if reg_type in (winreg.REG_SZ, winreg.REG_EXPAND_SZ) else winreg.REG_EXPAND_SZ
            winreg.SetValueEx(key, "Path", 0, save_type, new_val)
    except OSError:
        return False, False

    _broadcast_env_change()
    return True, False


def _remove_from_user_path(bin_dir: Path) -> bool:
    """Remove bin_dir from HKCU\\Environment\\Path on Windows. Returns True if modified."""
    if os.name != "nt":
        return False
    try:
        import winreg
    except ImportError:
        return False

    target_norm = _norm_dir(bin_dir)
    try:
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Environment",
            0,
            winreg.KEY_READ | winreg.KEY_SET_VALUE,
        ) as key:
            try:
                raw_val, reg_type = winreg.QueryValueEx(key, "Path")
            except FileNotFoundError:
                return False

            entries = [e.strip() for e in str(raw_val).split(";") if e.strip()]
            filtered = [e for e in entries if _norm_dir(e) != target_norm]
            if len(filtered) == len(entries):
                return False

            save_type = reg_type if reg_type in (winreg.REG_SZ, winreg.REG_EXPAND_SZ) else winreg.REG_EXPAND_SZ
            winreg.SetValueEx(key, "Path", 0, save_type, ";".join(filtered))
    except OSError:
        return False

    _broadcast_env_change()
    return True


def _validate_source_tree() -> list[str]:
    missing: list[str] = []
    for rel in (*COPY_FILES, *COPY_DIRS):
        if not (SOURCE_DIR / rel).exists():
            missing.append(rel)
    return missing


def _copy_app_files(install_dir: Path) -> bool:
    """Copy allowlisted app files into install_dir while preserving user state."""
    is_update = install_dir.exists()
    install_dir.mkdir(parents=True, exist_ok=True)

    for rel_file in COPY_FILES:
        src = SOURCE_DIR / rel_file
        dest = install_dir / rel_file
        shutil.copy2(src, dest)

    for rel_dir in COPY_DIRS:
        src = SOURCE_DIR / rel_dir
        dest = install_dir / rel_dir
        if dest.exists():
            shutil.rmtree(dest)
        shutil.copytree(src, dest, ignore=IGNORE_PATTERNS)

    for icon_rel in (APP_ICON_REL_PATH, UNINSTALL_ICON_REL_PATH):
        icon_src = SOURCE_DIR / icon_rel
        if icon_src.is_file():
            icon_dest = install_dir / icon_rel
            icon_dest.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(icon_src, icon_dest)

    # Preserve existing .venv/, config/, and logs/; ensure empty dirs exist.
    (install_dir / "config").mkdir(parents=True, exist_ok=True)
    (install_dir / "logs").mkdir(parents=True, exist_ok=True)
    return is_update


def _write_launcher(bin_dir: Path, install_dir: Path, start_menu_dir: Path) -> Path:
    """Write Windows CLI launcher locenvor.cmd."""
    bin_dir.mkdir(parents=True, exist_ok=True)
    launcher_path = bin_dir / f"{APP_NAME}.cmd"
    fallback_py = str(sys.executable)
    script = (
        "@echo off\r\n"
        "setlocal\r\n"
        f'if not defined LOCENVOR_INSTALL_DIR set "LOCENVOR_INSTALL_DIR={install_dir}"\r\n'
        f'if not defined LOCENVOR_BIN_DIR set "LOCENVOR_BIN_DIR={bin_dir}"\r\n'
        f'if not defined LOCENVOR_START_MENU_DIR set "LOCENVOR_START_MENU_DIR={start_menu_dir}"\r\n'
        'set "CORE_SCRIPT=%LOCENVOR_INSTALL_DIR%\\core.py"\r\n'
        'set "VENV_PYTHON=%LOCENVOR_INSTALL_DIR%\\.venv\\Scripts\\python.exe"\r\n'
        'if not exist "%CORE_SCRIPT%" (\r\n'
        '  echo Error: Locenvor not found at "%CORE_SCRIPT%" 1>&2\r\n'
        "  exit /b 1\r\n"
        ")\r\n"
        'if exist "%VENV_PYTHON%" (\r\n'
        '  "%VENV_PYTHON%" "%CORE_SCRIPT%" %*\r\n'
        ") else (\r\n"
        f'  "{fallback_py}" "%CORE_SCRIPT%" %*\r\n'
        ")\r\n"
        "exit /b %ERRORLEVEL%\r\n"
    )
    launcher_path.write_text(script, encoding="utf-8", newline="")
    return launcher_path


def _ps_quote(value: str) -> str:
    """Safely wrap a string in PowerShell single quotes."""
    return "'" + value.replace("'", "''") + "'"


def _build_shortcut_powershell_script(
    shortcut_path: Path,
    target_path: str,
    arguments: str,
    working_dir: Path,
    description: str,
    icon_path: Path | None = None,
) -> str:
    lines = [
        "$ErrorActionPreference = 'Stop'",
        "$wsh = New-Object -ComObject WScript.Shell",
        f"$shortcut = $wsh.CreateShortcut({_ps_quote(str(shortcut_path))})",
        f"$shortcut.TargetPath = {_ps_quote(str(target_path))}",
        f"$shortcut.Arguments = {_ps_quote(arguments)}",
        f"$shortcut.WorkingDirectory = {_ps_quote(str(working_dir))}",
        f"$shortcut.Description = {_ps_quote(description)}",
    ]
    if icon_path is not None and icon_path.is_file():
        icon_loc = f"{icon_path},0"
        lines.append(f"$shortcut.IconLocation = {_ps_quote(icon_loc)}")
    lines.append("$shortcut.Save()")
    return "; ".join(lines)


def _write_single_shortcut(
    ps_exe: str,
    shortcut_path: Path,
    target_path: str,
    arguments: str,
    working_dir: Path,
    description: str,
    icon_path: Path | None,
) -> Path | None:
    ps_script = _build_shortcut_powershell_script(
        shortcut_path=shortcut_path,
        target_path=target_path,
        arguments=arguments,
        working_dir=working_dir,
        description=description,
        icon_path=icon_path if (icon_path is not None and icon_path.is_file()) else None,
    )
    proc = subprocess.run(
        [ps_exe, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
        capture_output=True,
        text=True,
        check=False,
        **win_env.no_window_kwargs(),
    )
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout).strip()
        print(
            f"Warning: Could not create Start Menu shortcut {shortcut_path.name}: {err or proc.returncode}",
            file=sys.stderr,
        )
        return None
    return shortcut_path


def _write_start_menu_shortcuts(
    start_menu_dir: Path,
    install_dir: Path,
    launcher_path: Path,
) -> list[Path]:
    """Create Start Menu / Windows Search shortcuts for Locenvor and Uninstall Locenvor."""
    if os.name != "nt":
        return []
    ps_exe = shutil.which("powershell.exe") or shutil.which("powershell")
    if not ps_exe:
        print("Warning: powershell.exe not found; skipped creating Start Menu shortcuts.", file=sys.stderr)
        return []

    # Remove legacy flat shortcut from older versions so updates never leave duplicates.
    legacy_shortcut = start_menu_dir / f"{DISPLAY_NAME}.lnk"
    if legacy_shortcut.is_file():
        try:
            legacy_shortcut.unlink()
        except OSError:
            pass

    menu_folder = start_menu_dir / DISPLAY_NAME
    menu_folder.mkdir(parents=True, exist_ok=True)

    created: list[Path] = []
    app_shortcut_path = menu_folder / f"{DISPLAY_NAME}.lnk"
    core_path = install_dir / "core.py"
    app_icon_path = install_dir / APP_ICON_REL_PATH
    target_pythonw = win_env.pythonw_for(sys.executable)
    app_sc = _write_single_shortcut(
        ps_exe=ps_exe,
        shortcut_path=app_shortcut_path,
        target_path=target_pythonw,
        arguments=f'"{core_path}" --gui',
        working_dir=install_dir,
        description="Locenvor - Offline Local Document Converter",
        icon_path=app_icon_path,
    )
    if app_sc is not None:
        created.append(app_sc)

    uninstall_shortcut_path = menu_folder / f"Uninstall {DISPLAY_NAME}.lnk"
    uninstall_icon_path = install_dir / UNINSTALL_ICON_REL_PATH
    cmd_exe = shutil.which("cmd.exe") or os.environ.get("COMSPEC", r"C:\Windows\System32\cmd.exe")
    # WorkingDirectory must be outside install_dir so cmd.exe never locks it during self-uninstall.
    un_sc = _write_single_shortcut(
        ps_exe=ps_exe,
        shortcut_path=uninstall_shortcut_path,
        target_path=cmd_exe,
        arguments=f'/c ""{launcher_path}" --uninstall --pause"',
        working_dir=Path.home(),
        description="Uninstall Locenvor",
        icon_path=uninstall_icon_path,
    )
    if un_sc is not None:
        created.append(un_sc)

    return created


def _is_running_from_inside(target_dir: Path) -> bool:
    try:
        resolved_target = target_dir.resolve()
    except OSError:
        resolved_target = target_dir
    for candidate in (Path(sys.executable), Path(__file__)):
        try:
            resolved_cand = candidate.resolve()
            if resolved_cand == resolved_target or resolved_target in resolved_cand.parents:
                return True
        except OSError:
            continue
    return False


def _best_effort_cleanup(path: Path) -> None:
    if not path.exists():
        return
    if path.is_dir() and not path.is_symlink():
        for child in list(path.iterdir()):
            _best_effort_cleanup(child)
        try:
            path.rmdir()
        except OSError:
            pass
    else:
        try:
            path.unlink()
        except OSError:
            pass


def _schedule_deferred_rmdir(install_dir: Path) -> None:
    cmd_exe = shutil.which("cmd.exe") or os.environ.get("COMSPEC", "cmd.exe")
    cmd_line = f'timeout /t 2 /nobreak >nul & rmdir /s /q "{install_dir}"'
    try:
        subprocess.Popen(
            [cmd_exe, "/c", cmd_line],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            **win_env.detached_kwargs(),
        )
    except OSError:
        pass


def _is_web_server_running(timeout: float = 0.25) -> bool:
    try:
        with urllib.request.urlopen("http://127.0.0.1:3000/api/health", timeout=timeout) as resp:
            if resp.status != 200:
                return False
            data = json.loads(resp.read().decode("utf-8"))
            return isinstance(data, dict) and data.get("status") == "ok"
    except (OSError, urllib.error.URLError, json.JSONDecodeError, ValueError):
        return False


def _stop_running_web_server() -> None:
    """Best-effort shutdown of a running local web server before updating."""
    if not _is_web_server_running(timeout=0.25):
        return
    try:
        req = urllib.request.Request("http://127.0.0.1:3000/api/shutdown", method="POST")
        with urllib.request.urlopen(req, timeout=0.4):
            pass
    except (OSError, urllib.error.URLError, ValueError):
        pass
    deadline = time.monotonic() + 1.5
    while time.monotonic() < deadline:
        if not _is_web_server_running(timeout=0.15):
            break
        time.sleep(0.1)


def run_install(args: argparse.Namespace) -> int:
    install_dir = Path(args.install_dir).expanduser().resolve()
    bin_dir = Path(args.bin_dir).expanduser().resolve()
    start_menu_dir = Path(args.start_menu_dir).expanduser().resolve()

    if SOURCE_DIR == install_dir:
        print(
            f"Error: Cannot install from the install directory itself ({install_dir}).",
            file=sys.stderr,
        )
        return 1

    missing = _validate_source_tree()
    if missing:
        print(
            f"Error: Missing expected project item(s): {', '.join(missing)}",
            file=sys.stderr,
        )
        return 1

    create_shortcut = not args.no_shortcut
    menu_folder = start_menu_dir / DISPLAY_NAME
    action = "Update" if install_dir.exists() else "Install"
    print(f"{action} {DISPLAY_NAME}:")
    print(f"  App dir:    {install_dir}")
    print(f"  Launcher:   {bin_dir / f'{APP_NAME}.cmd'}")
    if create_shortcut:
        print(f"  Start Menu: {menu_folder}")

    if not args.yes and not _confirm(f"Proceed to {action.lower()}?", default_yes=True):
        print("Cancelled.")
        return 0

    if install_dir.exists():
        _stop_running_web_server()

    is_update = _copy_app_files(install_dir)
    launcher_path = _write_launcher(bin_dir, install_dir, start_menu_dir)
    shortcuts = (
        _write_start_menu_shortcuts(start_menu_dir, install_dir, launcher_path)
        if create_shortcut
        else []
    )
    path_updated, path_already_reg = _add_to_user_path(bin_dir)

    print(f"\n{'Updated' if is_update else 'Installed'} {DISPLAY_NAME} successfully.")
    if is_update:
        print("  Preserved existing .venv\\, config\\, and logs\\ (if present).")
    print(f"  App dir:    {install_dir}")
    print(f"  Launcher:   {launcher_path}")
    if shortcuts:
        print(f"  Start Menu: {menu_folder}")
        for sc_path in shortcuts:
            print(f"    - {sc_path.name}")
        print("  You can now press Win and search for 'Locenvor' or 'Uninstall Locenvor'.")

    if path_updated:
        print(f"\nAdded {bin_dir} to your user PATH.")
        print("  Open a new Command Prompt / PowerShell window to use the 'locenvor' command.")
    elif not path_already_reg and not _path_contains(bin_dir):
        print(
            f"\nNote: {bin_dir} is not currently on your PATH.\n"
            f"  Add it in Windows Environment Variables (or run: setx PATH \"%PATH%;{bin_dir}\")."
        )

    print("\nUsage:")
    print("  Start Menu / Search:       Press Win -> type 'Locenvor' -> Enter")
    print("  locenvor                   # Launch Web UI detached (http://localhost:3000)")
    print("  locenvor --cli             # Interactive terminal CLI")
    print("  locenvor --menu            # Choose between CLI and Browser UI")
    print("  locenvor --web             # Run Web UI in foreground (logs in terminal)")
    print("  locenvor -i file.pdf -t docx  # One-liner conversion mode")
    print("  locenvor --uninstall       # Uninstall Locenvor cleanly")
    if not win_env.venv_python(install_dir).exists():
        print("\nFirst run will launch interactive dependency setup inside the app directory.")
    return 0


def _pause_if_requested(args: argparse.Namespace) -> None:
    if not getattr(args, "pause", False) or args.yes:
        return
    if sys.stdin is None or not sys.stdin.isatty():
        return
    try:
        input("\nPress Enter to close...")
    except (EOFError, KeyboardInterrupt):
        pass


def run_uninstall(args: argparse.Namespace) -> int:
    install_dir = Path(args.install_dir).expanduser().resolve()
    bin_dir = Path(args.bin_dir).expanduser().resolve()
    start_menu_dir = Path(args.start_menu_dir).expanduser().resolve()
    launcher_path = bin_dir / f"{APP_NAME}.cmd"
    menu_folder = start_menu_dir / DISPLAY_NAME
    legacy_shortcut = start_menu_dir / f"{DISPLAY_NAME}.lnk"

    if (install_dir / ".git").exists():
        print(
            f"Error: Refusing to uninstall a git repository ({install_dir}).",
            file=sys.stderr,
        )
        _pause_if_requested(args)
        return 1

    existing: list[Path] = []
    for path in (install_dir, launcher_path, menu_folder, legacy_shortcut):
        if path.exists():
            if path != install_dir and install_dir in path.parents:
                continue
            existing.append(path)

    if not existing:
        _remove_from_user_path(bin_dir)
        print("Nothing to uninstall (no Locenvor installation found at those paths).")
        _pause_if_requested(args)
        return 0

    print("The following items will be removed:")
    for path in existing:
        print(f"  - {path}")

    if not args.yes and not _confirm("Proceed with uninstall?", default_yes=False):
        print("Cancelled.")
        _pause_if_requested(args)
        return 0

    if menu_folder.exists():
        shutil.rmtree(menu_folder)
    if legacy_shortcut.exists():
        legacy_shortcut.unlink()
    if launcher_path.exists() and install_dir not in launcher_path.parents:
        launcher_path.unlink()

    _remove_from_user_path(bin_dir)

    if install_dir.exists() and os.name == "nt" and _is_running_from_inside(install_dir):
        _best_effort_cleanup(install_dir)
        print("\nLocenvor uninstalled cleanly.")
        _pause_if_requested(args)
        if install_dir.exists():
            _schedule_deferred_rmdir(install_dir)
        return 0

    if install_dir.exists():
        shutil.rmtree(install_dir)

    print("\nLocenvor uninstalled cleanly.")
    _pause_if_requested(args)
    return 0


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="install.py",
        description="Install, update, or uninstall Locenvor for the current Windows user.",
    )
    parser.add_argument(
        "--install-dir",
        default=str(default_install_dir()),
        metavar="PATH",
        help=f"Application install directory (default: {default_install_dir()}).",
    )
    parser.add_argument(
        "--bin-dir",
        default=str(default_bin_dir()),
        metavar="PATH",
        help=f"Directory for the 'locenvor.cmd' launcher (default: {default_bin_dir()}).",
    )
    parser.add_argument(
        "--start-menu-dir",
        default=str(default_start_menu_dir()),
        metavar="PATH",
        help=f"Directory for the Start Menu shortcut (default: {default_start_menu_dir()}).",
    )
    shortcut_group = parser.add_mutually_exclusive_group()
    shortcut_group.add_argument(
        "--shortcut",
        action="store_true",
        help="Create the Start Menu / Windows Search shortcut (default).",
    )
    shortcut_group.add_argument(
        "--no-shortcut",
        action="store_true",
        help="Skip creating the Start Menu / Windows Search shortcut.",
    )
    parser.add_argument(
        "--uninstall",
        action="store_true",
        help="Remove the installed application, launcher, PATH entry, and shortcut.",
    )
    parser.add_argument(
        "--pause",
        action="store_true",
        help="Pause for Enter before closing after uninstalling (used by Start Menu shortcut).",
    )
    parser.add_argument(
        "-y",
        "--yes",
        action="store_true",
        help="Skip confirmation prompts.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)
    if args.uninstall:
        return run_uninstall(args)
    return run_install(args)


if __name__ == "__main__":
    raise SystemExit(main())
