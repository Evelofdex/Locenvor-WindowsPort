#!/usr/bin/env python3
"""
Offline Document Converter - Local Web UI (Flask backend).

Serves a single-page browser interface on http://localhost:3000 and delegates
every conversion request to core.py in one-liner CLI mode.
"""

from __future__ import annotations

import atexit
import json
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
import uuid
import zipfile
from pathlib import Path
from typing import Any

from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.serving import BaseWSGIServer, WSGIRequestHandler, make_server

WEB_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = WEB_DIR.parent.parent
CLI_DIR = PROJECT_ROOT / "convertion-interface" / "cli"
CORE_SCRIPT = PROJECT_ROOT / "core.py"

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
if str(CLI_DIR) not in sys.path:
    sys.path.insert(0, str(CLI_DIR))

import win_env  # noqa: E402
from formats import SOURCE_GROUPS, TARGET_FORMATS, ext_group  # noqa: E402

win_env.inject_external_tools_to_path()

VENV_PYTHON = win_env.venv_python(PROJECT_ROOT)

HOST = "127.0.0.1"
PORT = 3000
SERVER_URL = f"http://localhost:{PORT}"
MAX_UPLOAD_BYTES = 250 * 1024 * 1024
MAX_STORED_JOBS = 20
MAX_JOB_AGE_SEC = 3600
SETTINGS_FILE = PROJECT_ROOT / "config" / "settings.json"
VALID_THEMES = {"light", "dark"}
DEFAULT_SETTINGS: dict[str, Any] = {"theme": "light"}
CLIENT_HEARTBEAT_TIMEOUT_SEC = 8.0
CLIENT_LEAVE_GRACE_SEC = 2.5
WATCHDOG_POLL_SEC = 0.5

ANSI_RE = re.compile(r"\x1b\[[0-9;]*[A-Za-z]")
CTRL_CHARS_RE = re.compile(r"[\x00-\x1f\x7f]")

app = Flask(
    __name__,
    template_folder=str(WEB_DIR / "templates"),
    static_folder=str(WEB_DIR / "static"),
)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_BYTES

JOBS_ROOT = Path(tempfile.mkdtemp(prefix="locenvor_web_"))
atexit.register(shutil.rmtree, JOBS_ROOT, ignore_errors=True)

JOBS: dict[str, dict[str, Any]] = {}
JOBS_LOCK = threading.Lock()
_SERVER: BaseWSGIServer | None = None
_SERVER_LOCK = threading.Lock()
_SETTINGS_LOCK = threading.Lock()
_SETTINGS: dict[str, Any] = dict(DEFAULT_SETTINGS)

_CLIENTS_LOCK = threading.Lock()
_ACTIVE_CLIENTS: dict[str, float] = {}
_EVER_HAD_CLIENT = False
_LAST_PAGE_LOAD = 0.0
_LAST_LEAVE_AT = 0.0
_ACTIVE_CONVERSIONS = 0
_STOP_WATCHDOG = threading.Event()


class _QuietPingHandler(WSGIRequestHandler):
    def log_request(self, code: int | str = "-", size: int | str = "-") -> None:
        if getattr(self, "path", "").startswith("/api/client/"):
            return
        super().log_request(code, size)


def _write_settings_file(data: dict[str, Any]) -> None:
    SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
    SETTINGS_FILE.write_text(json.dumps(data, indent=2) + "\n", encoding="utf-8")


def load_or_init_settings() -> dict[str, Any]:
    with _SETTINGS_LOCK:
        if SETTINGS_FILE.is_file():
            try:
                loaded = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
                if not isinstance(loaded, dict):
                    raise ValueError("settings.json root must be an object")
            except (OSError, json.JSONDecodeError, ValueError):
                merged = dict(DEFAULT_SETTINGS)
                _write_settings_file(merged)
                _SETTINGS.clear()
                _SETTINGS.update(merged)
                return dict(_SETTINGS)

            merged = {**DEFAULT_SETTINGS, **loaded}
            theme = str(merged.get("theme", "light")).strip().lower()
            merged["theme"] = theme if theme in VALID_THEMES else "light"
            _SETTINGS.clear()
            _SETTINGS.update(merged)
            return dict(_SETTINGS)

        merged = dict(DEFAULT_SETTINGS)
        _write_settings_file(merged)
        _SETTINGS.clear()
        _SETTINGS.update(merged)
        return dict(_SETTINGS)


def save_settings(updates: dict[str, Any] | None = None) -> dict[str, Any]:
    with _SETTINGS_LOCK:
        current = dict(DEFAULT_SETTINGS)
        current.update(_SETTINGS)
        theme = str(current.get("theme", "light")).strip().lower()
        current["theme"] = theme if theme in VALID_THEMES else "light"

        if isinstance(updates, dict) and "theme" in updates:
            new_theme = str(updates["theme"]).strip().lower()
            if new_theme not in VALID_THEMES:
                raise ValueError(f"Invalid theme: '{updates['theme']}'. Expected 'light' or 'dark'.")
            current["theme"] = new_theme

        _SETTINGS.clear()
        _SETTINGS.update(current)
        _write_settings_file(current)
        return dict(_SETTINGS)


def _python_bin() -> str:
    return str(VENV_PYTHON) if VENV_PYTHON.is_file() else sys.executable


def _strip_ansi(text: str) -> str:
    return ANSI_RE.sub("", text).strip()


def _natural_sort_key(text: str) -> list[int | str]:
    parts = re.split(r"(\d+)", text.lower())
    return [int(part) if part.isdigit() else part for part in parts]


def _sanitize_filename(raw_name: str) -> str:
    normalized = (raw_name or "").replace("\\", "/")
    base = Path(normalized).name
    cleaned = CTRL_CHARS_RE.sub("", base).strip()
    if not cleaned:
        return "document"

    parsed = Path(cleaned)
    suffix = parsed.suffix.lower()
    stem = parsed.stem.strip(" .")
    if not stem:
        stem = "document"
    return f"{stem}{suffix}"


def _formats_payload() -> dict[str, Any]:
    return {
        "source_groups": [
            {
                "key": grp.key,
                "label": grp.label,
                "extensions": list(grp.extensions),
            }
            for grp in SOURCE_GROUPS
        ],
        "target_formats": [
            {
                "key": fmt.key,
                "ext": fmt.ext,
                "label": fmt.label,
                "group": fmt.group,
            }
            for fmt in TARGET_FORMATS
        ],
    }


def _normalize_ext(raw_ext: str) -> str:
    ext = (raw_ext or "").strip().lower()
    if not ext:
        return ""
    if not ext.startswith("."):
        ext = f".{ext}"
    if ext == ".jpeg":
        return ".jpg"
    if ext == ".tif":
        return ".tiff"
    return ext


def build_core_command(
    input_path: Path,
    output_dir: Path,
    target_ext: str,
    src_group_name: str,
    pdf_mode: str = "classic",
    image_docx_mode: str = "ocr",
) -> list[str]:
    norm_target = _normalize_ext(target_ext)
    cmd = [
        _python_bin(),
        str(CORE_SCRIPT),
        "-i",
        str(input_path),
        "-t",
        norm_target.lstrip("."),
        "-o",
        str(output_dir),
        "--overwrite",
        "-q",
    ]
    if src_group_name == "pdf" and norm_target == ".docx":
        cmd.extend(["--pdf-mode", pdf_mode])
    elif src_group_name == "image" and norm_target == ".docx":
        cmd.extend(["--image-docx-mode", image_docx_mode])
    return cmd


def _prune_old_jobs(max_jobs: int = MAX_STORED_JOBS, max_age_sec: int = MAX_JOB_AGE_SEC) -> None:
    now = time.time()
    dirs_to_remove: list[Path] = []
    with JOBS_LOCK:
        expired_ids = [
            jid for jid, meta in JOBS.items() if (now - meta["created_at"]) > max_age_sec
        ]
        for jid in expired_ids:
            meta = JOBS.pop(jid, None)
            if meta is not None:
                dirs_to_remove.append(meta["job_dir"])

        if len(JOBS) > max_jobs:
            ordered = sorted(JOBS.items(), key=lambda item: item[1]["created_at"])
            overflow = len(JOBS) - max_jobs
            for jid, meta in ordered[:overflow]:
                JOBS.pop(jid, None)
                dirs_to_remove.append(meta["job_dir"])

    for path in dirs_to_remove:
        shutil.rmtree(path, ignore_errors=True)


@app.errorhandler(413)
def handle_file_too_large(_err: Any) -> tuple[Any, int]:
    return (
        jsonify({"ok": False, "error": "Uploaded file exceeds the 250 MB size limit."}),
        413,
    )


@app.get("/")
def index() -> str:
    global _EVER_HAD_CLIENT, _LAST_PAGE_LOAD
    with _CLIENTS_LOCK:
        _EVER_HAD_CLIENT = True
        _LAST_PAGE_LOAD = time.monotonic()
    settings = load_or_init_settings()
    return render_template(
        "index.html",
        formats_json=json.dumps(_formats_payload()),
        initial_theme=settings["theme"],
    )


@app.get("/api/settings")
def api_get_settings() -> Any:
    return jsonify(load_or_init_settings())


@app.post("/api/settings")
def api_update_settings() -> tuple[Any, int]:
    payload = request.get_json(silent=True) or {}
    if not isinstance(payload, dict) or "theme" not in payload:
        return jsonify({"ok": False, "error": "Missing 'theme' field."}), 400
    try:
        saved = save_settings({"theme": payload["theme"]})
    except ValueError as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400
    return jsonify({"ok": True, "settings": saved}), 200


@app.get("/api/formats")
def api_formats() -> Any:
    return jsonify(_formats_payload())


@app.get("/api/health")
def api_health() -> Any:
    return jsonify({"status": "ok"})


@app.post("/api/convert")
def api_convert() -> tuple[Any, int]:
    uploaded = request.files.get("file")
    if uploaded is None or not uploaded.filename:
        return jsonify({"ok": False, "error": "No file uploaded."}), 400

    safe_name = _sanitize_filename(uploaded.filename)
    src_ext = Path(safe_name).suffix.lower()
    if not src_ext:
        return (
            jsonify({"ok": False, "error": "Uploaded file has no file extension."}),
            400,
        )

    try:
        src_group_name = ext_group(src_ext)
    except ValueError as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400

    source_group_key = (request.form.get("source_group") or "").strip()
    if source_group_key:
        by_key = {grp.key: grp for grp in SOURCE_GROUPS}
        selected_group = by_key.get(source_group_key)
        if selected_group is None:
            return jsonify({"ok": False, "error": "Invalid source file type group."}), 400
        if src_ext not in selected_group.extensions:
            expected = ", ".join(selected_group.extensions)
            return (
                jsonify(
                    {
                        "ok": False,
                        "error": (
                            f"Extension '{src_ext}' does not match "
                            f"{selected_group.label} (expected: {expected})."
                        ),
                    }
                ),
                400,
            )

    target_ext = _normalize_ext(request.form.get("target_ext") or "")
    supported_targets = {fmt.ext for fmt in TARGET_FORMATS}
    if target_ext not in supported_targets:
        return jsonify({"ok": False, "error": f"Unsupported target format: '{target_ext}'."}), 400

    norm_src_ext = _normalize_ext(src_ext)
    if target_ext == norm_src_ext:
        return (
            jsonify(
                {
                    "ok": False,
                    "error": f"Target format '{target_ext}' matches the source file extension.",
                }
            ),
            400,
        )

    pdf_mode = (request.form.get("pdf_mode") or "classic").strip().lower()
    if pdf_mode not in {"classic", "ml"}:
        return jsonify({"ok": False, "error": f"Invalid PDF mode: '{pdf_mode}'."}), 400

    image_docx_mode = (request.form.get("image_docx_mode") or "ocr").strip().lower()
    if image_docx_mode not in {"ocr", "embed"}:
        return (
            jsonify({"ok": False, "error": f"Invalid image DOCX mode: '{image_docx_mode}'."}),
            400,
        )

    _prune_old_jobs()

    job_id = uuid.uuid4().hex
    job_dir = JOBS_ROOT / job_id
    in_dir = job_dir / "input"
    out_dir = job_dir / "output"
    in_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    input_path = in_dir / safe_name
    try:
        uploaded.save(str(input_path))
    except OSError as exc:
        shutil.rmtree(job_dir, ignore_errors=True)
        return jsonify({"ok": False, "error": f"Failed to save upload: {exc}"}), 500

    cmd = build_core_command(
        input_path=input_path,
        output_dir=out_dir,
        target_ext=target_ext,
        src_group_name=src_group_name,
        pdf_mode=pdf_mode,
        image_docx_mode=image_docx_mode,
    )

    started = time.perf_counter()
    global _ACTIVE_CONVERSIONS
    with _CLIENTS_LOCK:
        _ACTIVE_CONVERSIONS += 1
    try:
        proc = subprocess.run(
            cmd,
            cwd=str(PROJECT_ROOT),
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            check=False,
            **win_env.no_window_kwargs(),
        )
    except OSError as exc:
        shutil.rmtree(job_dir, ignore_errors=True)
        return jsonify({"ok": False, "error": f"Failed to run converter CLI: {exc}"}), 500
    finally:
        with _CLIENTS_LOCK:
            _ACTIVE_CONVERSIONS = max(0, _ACTIVE_CONVERSIONS - 1)
    elapsed_sec = round(time.perf_counter() - started, 2)

    if proc.returncode != 0:
        clean_err = _strip_ansi(proc.stderr) or _strip_ansi(proc.stdout)
        if not clean_err:
            clean_err = f"Conversion failed (exit code {proc.returncode})."
        shutil.rmtree(job_dir, ignore_errors=True)
        return jsonify({"ok": False, "error": clean_err}), 500

    produced_files = sorted(
        (p for p in out_dir.rglob("*") if p.is_file()),
        key=lambda p: _natural_sort_key(p.relative_to(out_dir).as_posix()),
    )
    if not produced_files:
        shutil.rmtree(job_dir, ignore_errors=True)
        return (
            jsonify({"ok": False, "error": "Conversion completed but produced no output files."}),
            500,
        )

    file_map: dict[str, Path] = {}
    files_payload: list[dict[str, Any]] = []
    for path in produced_files:
        rel_path = path.relative_to(out_dir).as_posix()
        file_map[rel_path] = path
        quoted_rel = urllib.parse.quote(rel_path, safe="/")
        files_payload.append(
            {
                "name": path.name,
                "rel_path": rel_path,
                "size": path.stat().st_size,
                "download_url": f"/api/download/{job_id}/{quoted_rel}",
            }
        )

    zip_path: Path | None = None
    zip_url: str | None = None
    zip_name: str | None = None
    is_multi = len(produced_files) > 1
    if is_multi:
        zip_name = f"{input_path.stem}_{target_ext.lstrip('.')}.zip"
        zip_path = job_dir / zip_name
        try:
            with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for path in produced_files:
                    arcname = path.relative_to(out_dir).as_posix()
                    zf.write(path, arcname=arcname)
        except OSError as exc:
            shutil.rmtree(job_dir, ignore_errors=True)
            return jsonify({"ok": False, "error": f"Failed to package output zip: {exc}"}), 500
        zip_url = f"/api/download-zip/{job_id}"

    with JOBS_LOCK:
        JOBS[job_id] = {
            "created_at": time.time(),
            "job_dir": job_dir,
            "file_map": file_map,
            "zip_path": zip_path,
        }

    return (
        jsonify(
            {
                "ok": True,
                "job_id": job_id,
                "source_name": safe_name,
                "target_ext": target_ext,
                "elapsed_sec": elapsed_sec,
                "is_multi": is_multi,
                "files": files_payload,
                "zip_url": zip_url,
                "zip_name": zip_name,
            }
        ),
        200,
    )


@app.get("/api/download/<job_id>/<path:rel_path>")
def api_download(job_id: str, rel_path: str) -> Any:
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        file_path = job["file_map"].get(rel_path) if job else None

    if file_path is None or not file_path.is_file():
        return jsonify({"ok": False, "error": "Output file not found or expired."}), 404

    return send_file(file_path, as_attachment=True, download_name=file_path.name)


@app.get("/api/download-zip/<job_id>")
def api_download_zip(job_id: str) -> Any:
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        zip_path = job.get("zip_path") if job else None

    if zip_path is None or not zip_path.is_file():
        return jsonify({"ok": False, "error": "Archive not found or expired."}), 404

    return send_file(zip_path, as_attachment=True, download_name=zip_path.name)


def _shutdown_server() -> None:
    with _SERVER_LOCK:
        srv = _SERVER
    if srv is not None:
        srv.shutdown()


@app.post("/api/client/ping")
def api_client_ping() -> tuple[Any, int]:
    global _EVER_HAD_CLIENT
    payload = request.get_json(force=True, silent=True) or {}
    tab_id = str(payload.get("tab_id", "")).strip() if isinstance(payload, dict) else ""
    if tab_id:
        with _CLIENTS_LOCK:
            _ACTIVE_CLIENTS[tab_id] = time.monotonic()
            _EVER_HAD_CLIENT = True
    return jsonify({"ok": True}), 200


@app.post("/api/client/leave")
def api_client_leave() -> tuple[Any, int]:
    global _LAST_LEAVE_AT
    payload = request.get_json(force=True, silent=True) or {}
    if isinstance(payload, dict):
        theme = str(payload.get("theme", "")).strip().lower()
        if theme in VALID_THEMES:
            save_settings({"theme": theme})
        tab_id = str(payload.get("tab_id", "")).strip()
        with _CLIENTS_LOCK:
            if tab_id:
                _ACTIVE_CLIENTS.pop(tab_id, None)
            _LAST_LEAVE_AT = time.monotonic()
    return jsonify({"ok": True}), 200


def _check_clients_and_maybe_shutdown(now: float | None = None) -> bool:
    ts = time.monotonic() if now is None else now
    with _CLIENTS_LOCK:
        stale = [
            tid for tid, last_seen in _ACTIVE_CLIENTS.items()
            if (ts - last_seen) > CLIENT_HEARTBEAT_TIMEOUT_SEC
        ]
        for tid in stale:
            _ACTIVE_CLIENTS.pop(tid, None)

        if not _EVER_HAD_CLIENT:
            return False
        if _ACTIVE_CLIENTS:
            return False
        if _ACTIVE_CONVERSIONS > 0:
            return False

        idle_since = max(_LAST_LEAVE_AT, _LAST_PAGE_LOAD)
        return (ts - idle_since) >= CLIENT_LEAVE_GRACE_SEC


def _client_watchdog() -> None:
    while not _STOP_WATCHDOG.wait(WATCHDOG_POLL_SEC):
        if _check_clients_and_maybe_shutdown():
            print("\nAll browser tabs closed. Stopping local server...")
            _shutdown_server()
            break


@app.post("/api/shutdown")
def api_shutdown() -> tuple[Any, int]:
    payload = request.get_json(silent=True) or {}
    if isinstance(payload, dict) and str(payload.get("theme", "")).strip().lower() in VALID_THEMES:
        save_settings({"theme": payload["theme"]})
    else:
        save_settings()
    timer = threading.Timer(0.2, _shutdown_server)
    timer.daemon = True
    timer.start()
    return jsonify({"ok": True, "message": "Server stopped."}), 200


def _open_browser_when_ready(host: str, port: int, url: str) -> None:
    deadline = time.monotonic() + 5.0
    while time.monotonic() < deadline:
        try:
            with socket.create_connection((host, port), timeout=0.2):
                break
        except OSError:
            time.sleep(0.1)
    win_env.open_url(url)


def main() -> int:
    global _SERVER, _EVER_HAD_CLIENT, _LAST_PAGE_LOAD, _LAST_LEAVE_AT, _ACTIVE_CONVERSIONS
    settings = load_or_init_settings()
    print(f"\n=== Offline Document Converter (Local Web UI) ===")
    print(f"  URL: {SERVER_URL}")
    print(f"  Theme: {settings['theme']} ({SETTINGS_FILE})")
    print("  Mode: 100% offline local Flask server (wraps core.py CLI)")
    print("  Close all browser tabs, click 'Close site', or press Ctrl+C to stop.\n")

    with _CLIENTS_LOCK:
        _ACTIVE_CLIENTS.clear()
        _EVER_HAD_CLIENT = False
        _LAST_PAGE_LOAD = 0.0
        _LAST_LEAVE_AT = 0.0
        _ACTIVE_CONVERSIONS = 0
    _STOP_WATCHDOG.clear()

    try:
        server = make_server(
            HOST,
            PORT,
            app,
            threaded=True,
            request_handler=_QuietPingHandler,
        )
    except OSError as exc:
        print(f"Error: Could not start server on {SERVER_URL}: {exc}", file=sys.stderr)
        return 1

    with _SERVER_LOCK:
        _SERVER = server

    opener = threading.Thread(
        target=_open_browser_when_ready,
        args=(HOST, PORT, SERVER_URL),
        daemon=True,
    )
    opener.start()

    watchdog = threading.Thread(
        target=_client_watchdog,
        daemon=True,
    )
    watchdog.start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        _STOP_WATCHDOG.set()
        save_settings()
        with _SERVER_LOCK:
            _SERVER = None
        server.server_close()
        print("\nServer stopped.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
