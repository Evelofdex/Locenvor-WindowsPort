#!/usr/bin/env python3
"""
Offline Document Converter - Core Entry Point (Windows).

Startup flow:
1. Check ./config/core_state.json.
2. If absent OR first_setup_fulfilled is False:
   - Run interactive check_deps.py setup and persist state to ./config/core_state.json.
   - Only mark first_setup_fulfilled = True when both first_time_install and
     package_fulfilled are True.
   - Stop if dependencies are still not fulfilled.
3. If first_setup_fulfilled is True:
   - Run fast_checkDeps.verify_or_stop() silently.
   - Route by flags:
     - No flags: launch Local Web UI detached (http://localhost:3000)
     - --gui: Start Menu / Windows Search windowless launch (opens console only if setup needed)
     - --gui-setup: interactive setup window spawned by --gui when dependencies are missing
     - --cli: launch interactive terminal CLI
     - --menu: prompt between CLI and Browser UI
     - --web: run Local Web UI in foreground (terminal logs)
     - --uninstall: uninstall Locenvor cleanly
     - Other flags (e.g. -i ... -t ...): one-liner CLI mode
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any

import check_deps
import fast_checkDeps
import win_env

PROJECT_ROOT = Path(__file__).resolve().parent
CORE_STATE_FILE = PROJECT_ROOT / "config" / "core_state.json"
CLI_SCRIPT = PROJECT_ROOT / "convertion-interface" / "cli" / "cli_method.py"
WEB_SCRIPT = PROJECT_ROOT / "convertion-interface" / "local-website" / "app.py"
VENV_PYTHON = win_env.venv_python(PROJECT_ROOT)
VENV_PYTHONW = win_env.venv_pythonw(PROJECT_ROOT)

WEB_HOST = "127.0.0.1"
WEB_PORT = 3000
WEB_URL = f"http://localhost:{WEB_PORT}"
WEB_HEALTH_URL = f"http://{WEB_HOST}:{WEB_PORT}/api/health"
WEB_LOG_FILE = PROJECT_ROOT / "logs" / "web_server.log"


def _safe_print(msg: str, *, file: Any = None) -> None:
    target = sys.stdout if file is None else file
    if target is None:
        return
    try:
        print(msg, file=target)
    except OSError:
        pass


def load_core_state() -> dict[str, Any] | None:
    if not CORE_STATE_FILE.is_file():
        return None
    try:
        data = json.loads(CORE_STATE_FILE.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return data
    except (OSError, json.JSONDecodeError):
        pass
    return None


def needs_first_setup(state: dict[str, Any] | None) -> bool:
    if state is None:
        return True
    return not bool(state.get("first_setup_fulfilled", False))


def run_app(deps_state: dict[str, Any] | None, cli_args: list[str] | None = None) -> int:
    """Launch cli_method.py inside .venv once dependencies are verified."""
    if not CLI_SCRIPT.is_file():
        _safe_print(f"Error: {CLI_SCRIPT.name} not found.", file=sys.stderr)
        return 1

    python_bin = str(VENV_PYTHON) if VENV_PYTHON.is_file() else sys.executable
    proc = subprocess.run([python_bin, str(CLI_SCRIPT), *(cli_args or [])], check=False)
    return proc.returncode


def _is_web_server_running(timeout: float = 0.25) -> bool:
    """Return True if Locenvor's local web server is responding on /api/health."""
    try:
        with urllib.request.urlopen(WEB_HEALTH_URL, timeout=timeout) as resp:
            if resp.status != 200:
                return False
            data = json.loads(resp.read().decode("utf-8"))
            return isinstance(data, dict) and data.get("status") == "ok"
    except (OSError, urllib.error.URLError, json.JSONDecodeError, ValueError):
        return False


def _open_browser_detached(url: str) -> None:
    """Open URL in the default browser without flashing a console window."""
    win_env.open_url(url)


def run_web_app(deps_state: dict[str, Any] | None, detached: bool = False) -> int:
    """Launch the local Flask web UI (localhost:3000) inside .venv."""
    if not WEB_SCRIPT.is_file():
        _safe_print(f"Error: {WEB_SCRIPT} not found.", file=sys.stderr)
        return 1

    if not detached:
        python_bin = str(VENV_PYTHON) if VENV_PYTHON.is_file() else sys.executable
        proc = subprocess.run([python_bin, str(WEB_SCRIPT)], check=False)
        return proc.returncode

    if _is_web_server_running():
        _open_browser_detached(WEB_URL)
        _safe_print(f"Locenvor is already running at {WEB_URL} (opened in browser).")
        return 0

    if VENV_PYTHONW.is_file():
        python_bin = str(VENV_PYTHONW)
    elif VENV_PYTHON.is_file():
        python_bin = str(VENV_PYTHON)
    else:
        python_bin = win_env.pythonw_for(sys.executable)

    WEB_LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    with WEB_LOG_FILE.open("a", encoding="utf-8") as log_fh:
        proc = subprocess.Popen(
            [python_bin, str(WEB_SCRIPT)],
            cwd=str(PROJECT_ROOT),
            stdin=subprocess.DEVNULL,
            stdout=log_fh,
            stderr=log_fh,
            **win_env.detached_kwargs(),
        )

    deadline = time.monotonic() + 5.0
    while time.monotonic() < deadline:
        rc = proc.poll()
        if rc is not None:
            _safe_print(
                f"Error: Locenvor web server exited early (code {rc}). Check logs: {WEB_LOG_FILE}",
                file=sys.stderr,
            )
            return 1
        if _is_web_server_running(timeout=0.2):
            _safe_print(f"Locenvor started in background at {WEB_URL}")
            return 0
        time.sleep(0.1)

    _safe_print(f"Locenvor launching in background at {WEB_URL} (logs: {WEB_LOG_FILE})")
    return 0


def _console_python_bin() -> str:
    """Return a console-attached python.exe for interactive setup prompts."""
    if VENV_PYTHON.is_file():
        return str(VENV_PYTHON)
    exe_path = Path(sys.executable)
    if exe_path.name.lower() == "pythonw.exe":
        sibling = exe_path.with_name("python.exe")
        if sibling.is_file():
            return str(sibling)
    for name in ("python.exe", "python"):
        found = shutil.which(name)
        if found:
            return found
    return sys.executable


def _spawn_gui_setup_console() -> None:
    """Open a visible console window to run first-time or missing-dependency setup."""
    console_py = _console_python_bin()
    core_path = str(Path(__file__).resolve())
    subprocess.Popen(
        [console_py, core_path, "--gui-setup"],
        cwd=str(PROJECT_ROOT),
        **win_env.new_console_kwargs(),
    )


def _pause_before_close() -> None:
    if sys.stdin is None or not sys.stdin.isatty():
        return
    try:
        input("\nPress Enter to close...")
    except (EOFError, KeyboardInterrupt):
        pass


def run_gui_launch() -> int:
    """Start Menu / Windows Search entry point (launched via pythonw.exe)."""
    state = load_core_state()
    if needs_first_setup(state):
        _spawn_gui_setup_console()
        return 0

    deps_state = fast_checkDeps.run_fast_check(update_state=True)
    if not deps_state.get("package_fulfilled", False):
        _spawn_gui_setup_console()
        return 0

    return run_web_app(deps_state, detached=True)


def run_gui_setup() -> int:
    """Interactive console flow spawned by --gui when setup or repairs are required."""
    state = load_core_state()
    if needs_first_setup(state):
        _, latest_state = check_deps.run_interactive_setup()
        if not latest_state.get("first_setup_fulfilled", False):
            _safe_print("\nSetup incomplete. Core stopped.", file=sys.stderr)
            _pause_before_close()
            return 1
        deps_state = latest_state
    else:
        try:
            deps_state = fast_checkDeps.verify_or_stop()
        except SystemExit as exc:
            code = exc.code if isinstance(exc.code, int) else 1
            if code != 0:
                _pause_before_close()
            return code

    return run_web_app(deps_state, detached=True)


def prompt_interface_mode() -> str | None:
    """Prompt the user to choose between terminal CLI and local browser UI."""
    print(check_deps.bold("\nSelect interface mode:"))
    print(f"  [{check_deps.cyan('1')}] CLI (Terminal)")
    print(f"  [{check_deps.cyan('2')}] Browser (Local Web UI - http://localhost:3000)")
    print(f"  [{check_deps.dim('0')}] Exit")

    try:
        while True:
            choice = input(check_deps.bold("\nMode [1/2]: ")).strip().lower()
            if choice in {"0", "q", "quit", "exit"}:
                return None
            if choice in {"1", "cli"}:
                return "cli"
            if choice in {"2", "web", "browser"}:
                return "web"
            print(check_deps.yellow("Invalid selection. Enter 1, 2, or 0 to exit."))
    except (EOFError, KeyboardInterrupt):
        print()
        return None


def _stop_running_web_server() -> None:
    """Best-effort shutdown of a running local web server before uninstalling."""
    if not _is_web_server_running(timeout=0.25):
        return
    try:
        req = urllib.request.Request(
            f"http://{WEB_HOST}:{WEB_PORT}/api/shutdown",
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=0.4):
            pass
    except (OSError, urllib.error.URLError, ValueError):
        pass

    deadline = time.monotonic() + 1.5
    while time.monotonic() < deadline:
        if not _is_web_server_running(timeout=0.15):
            break
        time.sleep(0.1)


def run_uninstall(uninstall_args: list[str]) -> int:
    """Uninstall Locenvor without requiring .venv or third-party dependencies."""
    install_script = PROJECT_ROOT / "install.py"
    if not install_script.is_file():
        _safe_print(f"Error: {install_script} not found.", file=sys.stderr)
        return 1

    _stop_running_web_server()
    import install

    return install.main(["--uninstall", *uninstall_args])


def main(argv: list[str] | None = None) -> int:
    win_env.enable_windows_ansi()
    win_env.ensure_utf8_stdio()
    win_env.inject_external_tools_to_path()

    args = list(sys.argv[1:] if argv is None else argv)
    if "-h" in args or "--help" in args:
        return run_app(None, args)
    if args and args[0] == "--uninstall":
        return run_uninstall(args[1:])
    if args == ["--gui"]:
        return run_gui_launch()
    if args == ["--gui-setup"]:
        return run_gui_setup()

    state = load_core_state()

    if needs_first_setup(state):
        _, latest_state = check_deps.run_interactive_setup()
        if not latest_state.get("first_setup_fulfilled", False):
            _safe_print("\nSetup incomplete. Core stopped.", file=sys.stderr)
            return 1
        deps_state = latest_state
    else:
        # Silent fast check: returns deps_state if OK, or warns and exits core.py if missing
        deps_state = fast_checkDeps.verify_or_stop()

    if not args:
        return run_web_app(deps_state, detached=True)
    if args == ["--cli"]:
        return run_app(deps_state, [])
    if args == ["--web"]:
        return run_web_app(deps_state, detached=False)
    if args == ["--menu"]:
        mode = prompt_interface_mode()
        if mode is None:
            print("Goodbye.")
            return 0
        if mode == "web":
            return run_web_app(deps_state, detached=True)
        return run_app(deps_state, [])
    return run_app(deps_state, args)


if __name__ == "__main__":
    raise SystemExit(main())
