"""Local live dashboard for running and monitoring the ACM Sponsor Scraper pipeline."""

from __future__ import annotations

import json
import os
import subprocess
import sys
import threading
from collections import deque
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse

from dotenv import load_dotenv

from scraper_common import COMPANIES_COLS, CONTACTS_COLS, SOURCES_COLS, load_lines_file, load_or_create_workbook, sheet_rows_as_dicts

BASE_DIR = Path(__file__).resolve().parent
STATIC_INDEX = BASE_DIR / "static" / "index.html"
HOST = "127.0.0.1"
PORT = 8765

ALLOWED_ACTIONS = {"discover", "scrape", "clean", "contacts", "contacts_free"}

STATE_LOCK = threading.Lock()
CURRENT_PROC: subprocess.Popen[str] | None = None
CURRENT_ACTION: str = "idle"
LOG_LINES: deque[str] = deque(maxlen=400)


def _safe_xlsx_name(raw_name: str, default: str = "sponsors.xlsx") -> str:
    """Validate and resolve a safe .xlsx filename inside BASE_DIR."""
    cleaned = os.path.basename((raw_name or default).strip())
    if not cleaned or not cleaned.endswith(".xlsx") or any(ch in cleaned for ch in '<>:"/\\|?*'):
        cleaned = default
    resolved = (BASE_DIR / cleaned).resolve()
    if not str(resolved).startswith(str(BASE_DIR) + os.sep):
        raise ValueError("Invalid workbook path")
    return cleaned


def _clamp_int(val: object, default: int, low: int, high: int) -> int:
    try:
        return max(low, min(high, int(val)))  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return default


def _clamp_float(val: object, default: float, low: float, high: float) -> float:
    try:
        return max(low, min(high, float(val)))  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return default


def _build_command(action: str, payload: dict) -> list[str]:
    """Build a strictly allow-listed command list for subprocess.Popen."""
    workbook = _safe_xlsx_name(str(payload.get("workbook", "sponsors.xlsx")))
    if action == "discover":
        limit = _clamp_int(payload.get("limit"), 10, 1, 200)
        since = _clamp_int(payload.get("since"), 2023, 2015, 2030)
        delay = _clamp_float(payload.get("delay"), 3.0, 0.5, 30.0)
        return [
            sys.executable, "-u", str(BASE_DIR / "auto_discover.py"),
            "--platforms", "platforms.txt",
            "--limit-per-platform", str(limit),
            "--since", str(since),
            "--delay", str(delay),
            "--workbook", workbook,
        ]
    if action == "scrape":
        delay = _clamp_float(payload.get("delay"), 2.0, 0.5, 30.0)
        budget = _clamp_int(payload.get("budget"), 30, 0, 500)
        return [
            sys.executable, "-u", str(BASE_DIR / "sponsor_scraper.py"),
            "--out", workbook,
            "--delay", str(delay),
            "--fallback-budget", str(budget),
        ]
    if action == "clean":
        return [
            sys.executable, "-u", str(BASE_DIR / "sponsor_scraper.py"),
            "--out", workbook,
            "--clean",
        ]
    if action in ("contacts", "contacts_free"):
        limit = _clamp_int(payload.get("limit"), 10, 1, 200)
        budget = _clamp_int(payload.get("budget"), 100, 1, 2000)
        delay = _clamp_float(payload.get("delay"), 1.0, 0.5, 30.0)
        cmd = [
            sys.executable, "-u", str(BASE_DIR / "firecrawl_contacts.py"),
            "--in", workbook,
            "--limit", str(limit),
            "--budget", str(budget),
            "--delay", str(delay),
        ]
        if action == "contacts_free":
            cmd.extend(["--free", "--auto-keep"])
        return cmd
    raise ValueError("Unsupported action")


def _stream_process(proc: subprocess.Popen[str], action: str) -> None:
    """Read stdout/stderr from subprocess into LOG_LINES."""
    global CURRENT_PROC, CURRENT_ACTION
    assert proc.stdout is not None
    for line in proc.stdout:
        with STATE_LOCK:
            LOG_LINES.append(line.rstrip("\r\n"))
    code = proc.wait()
    with STATE_LOCK:
        LOG_LINES.append(f"[{action}] finished with exit code {code}")
        CURRENT_PROC = None
        CURRENT_ACTION = "idle"


def _get_stats(workbook_name: str) -> dict:
    """Collect live counts and top companies from workbook and text files."""
    wb_file = _safe_xlsx_name(workbook_name)
    wb_path = BASE_DIR / wb_file
    companies: list[dict[str, str]] = []
    contacts_rows: list[dict[str, str]] = []
    sources_count = 0

    if wb_path.exists():
        try:
            wb = load_or_create_workbook(wb_path)
            companies = sheet_rows_as_dicts(wb["Companies"], COMPANIES_COLS)
            contacts_rows = sheet_rows_as_dicts(wb["Contacts"], CONTACTS_COLS)
            sources_count = len(sheet_rows_as_dicts(wb["Sources"], SOURCES_COLS))
        except Exception:
            pass

    contacts_with_info = [
        c for c in contacts_rows if c.get("email") or c.get("person_name")
    ]

    discovered_count = len(load_lines_file(BASE_DIR / "discovered_urls.txt"))
    blocked_count = len(load_lines_file(BASE_DIR / "blocked_urls.txt"))
    has_key = bool(os.getenv("FIRECRAWL_API_KEY", "").strip())

    with STATE_LOCK:
        running = CURRENT_PROC is not None and CURRENT_PROC.poll() is None
        action = CURRENT_ACTION
        logs = list(LOG_LINES)

    return {
        "running": running,
        "action": action,
        "workbook": wb_file,
        "has_firecrawl_key": has_key,
        "counts": {
            "discovered_urls": discovered_count,
            "sources_scraped": sources_count,
            "companies": len(companies),
            "contacts": len(contacts_rows),
            "blocked_urls": blocked_count,
        },
        "top_companies": companies[:25],
        "contacts_preview": contacts_with_info[:30],
        "logs": logs,
    }


class DashboardHandler(BaseHTTPRequestHandler):
    """Serve static HTML and JSON API endpoints on 127.0.0.1."""

    def log_message(self, format: str, *args) -> None:
        return  # Keep console clean

    def _send_json(self, status: int, data: dict) -> None:
        body = json.dumps(data).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/":
            if not STATIC_INDEX.exists():
                self.send_error(HTTPStatus.NOT_FOUND)
                return
            html = STATIC_INDEX.read_bytes()
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(html)))
            self.end_headers()
            self.wfile.write(html)
            return

        if parsed.path == "/api/status":
            wb_name = "sponsors.xlsx"
            if parsed.query.startswith("workbook="):
                wb_name = parsed.query.split("=", 1)[1]
            try:
                self._send_json(HTTPStatus.OK, _get_stats(wb_name))
            except ValueError:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "Invalid workbook name"})
            return

        self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        global CURRENT_PROC, CURRENT_ACTION
        parsed = urlparse(self.path)

        if parsed.path == "/api/stop":
            with STATE_LOCK:
                if CURRENT_PROC is not None and CURRENT_PROC.poll() is None:
                    CURRENT_PROC.terminate()
                    LOG_LINES.append("[ui] Termination signal sent.")
            self._send_json(HTTPStatus.OK, {"ok": True})
            return

        if parsed.path == "/api/run":
            length = min(int(self.headers.get("Content-Length", "0") or 0), 8192)
            raw = self.rfile.read(length) if length > 0 else b"{}"
            try:
                payload = json.loads(raw.decode("utf-8"))
            except json.JSONDecodeError:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "Invalid JSON"})
                return

            action = str(payload.get("action", "")).strip()
            if action not in ALLOWED_ACTIONS:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "Invalid action"})
                return

            with STATE_LOCK:
                if CURRENT_PROC is not None and CURRENT_PROC.poll() is None:
                    self._send_json(HTTPStatus.CONFLICT, {"error": "A job is already running"})
                    return
                try:
                    cmd = _build_command(action, payload)
                except ValueError as exc:
                    self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
                    return

                LOG_LINES.clear()
                LOG_LINES.append(f"[{action}] Starting...")
                CURRENT_ACTION = action
                CURRENT_PROC = subprocess.Popen(
                    cmd,
                    cwd=str(BASE_DIR),
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True,
                    bufsize=1,
                )
                threading.Thread(target=_stream_process, args=(CURRENT_PROC, action), daemon=True).start()

            self._send_json(HTTPStatus.OK, {"ok": True, "action": action})
            return

        self.send_error(HTTPStatus.NOT_FOUND)


def main() -> None:
    load_dotenv()
    server = ThreadingHTTPServer((HOST, PORT), DashboardHandler)
    print(f"ACM Sponsor Scraper UI running at http://{HOST}:{PORT}", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down UI server.", flush=True)
        server.server_close()


if __name__ == "__main__":
    main()
