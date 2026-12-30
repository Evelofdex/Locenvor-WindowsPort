"""Terminal formatting helpers and StepRunner left-side loading spinner."""

from __future__ import annotations

import contextlib
import io
import os
import sys
import threading
import time
from pathlib import Path
from typing import Callable, TypeVar

_PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import win_env  # noqa: E402

win_env.enable_windows_ansi()
win_env.ensure_utf8_stdio()

T = TypeVar("T")

IS_TTY = bool(sys.stdout is not None and sys.stdout.isatty())
USE_COLOR = IS_TTY and os.environ.get("NO_COLOR") is None


def _spinner_frames() -> tuple[str, ...]:
    enc = (getattr(sys.stdout, "encoding", "") or "").lower()
    if "utf" in enc:
        return ("⠋", "⠙", "⠹", "⠸", "⠼", "⠴", "⠦", "⠧", "⠇", "⠏")
    return ("-", "\\", "|", "/")


def _color(text: str, code: str) -> str:
    return f"\033[{code}m{text}\033[0m" if USE_COLOR else text


def green(text: str) -> str:
    return _color(text, "32")


def red(text: str) -> str:
    return _color(text, "31")


def yellow(text: str) -> str:
    return _color(text, "33")


def cyan(text: str) -> str:
    return _color(text, "36")


def bold(text: str) -> str:
    return _color(text, "1")


def dim(text: str) -> str:
    return _color(text, "2")


@contextlib.contextmanager
def _silence_fds():
    """Redirect OS-level stdout/stderr (fd 1 & 2) to devnull, yielding a live stdout writer."""
    if sys.stdout is None or sys.stderr is None:
        yield io.StringIO()
        return
    try:
        sys.stdout.flush()
        sys.stderr.flush()
        saved_out = os.dup(1)
        saved_err = os.dup(2)
    except OSError:
        yield sys.stdout
        return
    live_out = os.fdopen(
        os.dup(saved_out), "w", encoding=sys.stdout.encoding or "utf-8", buffering=1
    )
    devnull_fd = os.open(os.devnull, os.O_WRONLY)
    try:
        os.dup2(devnull_fd, 1)
        os.dup2(devnull_fd, 2)
        yield live_out
    finally:
        os.dup2(saved_out, 1)
        os.dup2(saved_err, 2)
        os.close(devnull_fd)
        os.close(saved_out)
        os.close(saved_err)
        live_out.close()


class StepRunner:
    """Runs conversion steps one by one with a live loading animation on the left."""

    FRAMES = _spinner_frames()

    def __init__(self, quiet: bool = False) -> None:
        self.quiet = quiet

    def run(self, label: str, fn: Callable[[], T], quiet_libs: bool = True) -> T:
        if self.quiet:
            if quiet_libs:
                with _silence_fds():
                    return fn()
            return fn()

        start = time.perf_counter()
        stop_event = threading.Event()

        def _execute(out_stream) -> T:
            def _spin() -> None:
                idx = 0
                while not stop_event.is_set():
                    frame = self.FRAMES[idx % len(self.FRAMES)]
                    out_stream.write(f"\r\033[K  {cyan(f'[{frame}]')} {label}...")
                    out_stream.flush()
                    idx += 1
                    stop_event.wait(0.08)

            spinner_thread: threading.Thread | None = None
            if IS_TTY:
                spinner_thread = threading.Thread(target=_spin, daemon=True)
                spinner_thread.start()
            else:
                out_stream.write(f"  [..] {label}...\n")
                out_stream.flush()

            try:
                result = fn()
            except Exception as exc:
                stop_event.set()
                if spinner_thread is not None:
                    spinner_thread.join()
                elapsed = time.perf_counter() - start
                line = f"  {red('[FAIL]')} {label}  {dim(f'({elapsed:.2f}s)')}"
                out_stream.write(f"\r\033[K{line}\n" if IS_TTY else f"{line}\n")
                out_stream.flush()
                raise exc

            stop_event.set()
            if spinner_thread is not None:
                spinner_thread.join()

            elapsed = time.perf_counter() - start
            line = f"  {green('[ OK ]')} {label}  {dim(f'({elapsed:.2f}s)')}"
            out_stream.write(f"\r\033[K{line}\n" if IS_TTY else f"{line}\n")
            out_stream.flush()
            return result

        if quiet_libs:
            with _silence_fds() as live_out:
                return _execute(live_out)
        return _execute(sys.stdout)
