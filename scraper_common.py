"""Shared utilities for URL normalization, robots.txt checks, and atomic Excel I/O."""

from __future__ import annotations

import os
import random
import shutil
import tempfile
import time
from datetime import date
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse
from urllib.robotparser import RobotFileParser

import openpyxl
import requests

USER_AGENT = os.getenv(
    "ACM_USER_AGENT",
    "ACM-AISSMS-IOIT-SponsorResearch/1.0 (contact: YOUR_EMAIL_HERE)",
)

TRACKING_PARAMS = {"fbclid", "gclid", "mc_cid", "mc_eid", "ref", "source"}
SECOND_LEVEL_TLDS = {
    "co.in", "ac.in", "org.in", "edu.in", "net.in", "gov.in",
    "co.uk", "org.uk", "ac.uk", "com.au", "edu.au", "org.au",
}

COMPANIES_COLS = [
    "company", "website", "domain", "times_seen", "first_seen", "last_seen",
    "confidence", "region_fit", "platforms", "sources", "category", "decision",
]
CONTACTS_COLS = [
    "company", "domain", "person_name", "title", "priority", "email",
    "email_status", "verify_status", "verified_by", "verified_on",
    "source_page", "linkedin_url", "needs_review", "note",
]
SOURCES_COLS = ["url", "platform", "tier_used", "status", "companies_found", "date"]
REJECTED_COLS = ["domain", "reason", "date"]
LOG_COLS = ["script", "started", "finished", "urls_ok", "urls_failed", "credits_used", "notes"]

SHEET_SCHEMAS = {
    "Companies": COMPANIES_COLS,
    "Contacts": CONTACTS_COLS,
    "Sources": SOURCES_COLS,
    "Rejected": REJECTED_COLS,
    "Log": LOG_COLS,
}


def today_str() -> str:
    """Return today's ISO date string."""
    return date.today().isoformat()


def polite_sleep(base_delay: float) -> None:
    """Sleep for base_delay plus small random jitter."""
    if base_delay > 0:
        time.sleep(base_delay + random.uniform(0.15, 0.75))


def normalize_url(raw_url: str) -> str:
    """Normalize URL: lowercase host, strip tracking params, fragment, and trailing slash."""
    url = raw_url.strip()
    if not url:
        return ""
    if not url.startswith(("http://", "https://")):
        url = f"https://{url}"
    parsed = urlparse(url)
    host = (parsed.hostname or "").lower()
    if not host:
        return ""
    port = f":{parsed.port}" if parsed.port and parsed.port not in (80, 443) else ""
    filtered_qs = [
        (k, v)
        for k, v in parse_qsl(parsed.query, keep_blank_values=False)
        if not k.lower().startswith("utm_") and k.lower() not in TRACKING_PARAMS
    ]
    path = parsed.path.rstrip("/") or ""
    return urlunparse((
        parsed.scheme.lower(),
        f"{host}{port}",
        path,
        "",
        urlencode(filtered_qs),
        "",
    ))


def extract_registered_domain(url_or_host: str) -> str:
    """Reduce a URL or hostname to its registered domain (e.g. www.acme.co.in -> acme.co.in)."""
    text = url_or_host.strip().lower()
    if not text:
        return ""
    if "://" in text:
        host = (urlparse(text).hostname or "").lower()
    else:
        host = text.split("/")[0].split(":")[0]
    if host.startswith("www."):
        host = host[4:]
    parts = [p for p in host.split(".") if p]
    if len(parts) <= 2:
        return ".".join(parts)
    last_two = ".".join(parts[-2:])
    if last_two in SECOND_LEVEL_TLDS and len(parts) >= 3:
        return ".".join(parts[-3:])
    return last_two


def load_lines_file(path: str | Path) -> list[str]:
    """Read non-empty, non-comment lines from a text file."""
    file_path = Path(path)
    if not file_path.exists():
        return []
    lines: list[str] = []
    for line in file_path.read_text(encoding="utf-8").splitlines():
        cleaned = line.strip()
        if cleaned and not cleaned.startswith("#"):
            lines.append(cleaned)
    return lines


def is_skipped_domain(domain: str, skip_domains: set[str]) -> bool:
    """Return True if domain matches or is a subdomain of any domain in skip_domains."""
    if not domain:
        return True
    d = domain.lower()
    return any(d == skip or d.endswith(f".{skip}") for skip in skip_domains)


def can_fetch(
    url: str,
    user_agent: str = USER_AGENT,
    cache: dict[str, RobotFileParser | None] | None = None,
    timeout: int = 10,
) -> bool:
    """Check robots.txt for url. Returns False only when explicitly disallowed."""
    parsed = urlparse(url)
    if not parsed.scheme or not parsed.netloc:
        return False
    origin = f"{parsed.scheme}://{parsed.netloc}"
    robots_url = f"{origin}/robots.txt"

    rp: RobotFileParser | None = None
    if cache is not None and origin in cache:
        rp = cache[origin]
    else:
        rp = RobotFileParser()
        rp.set_url(robots_url)
        try:
            resp = requests.get(robots_url, headers={"User-Agent": user_agent}, timeout=timeout)
            if resp.status_code == 200:
                rp.parse(resp.text.splitlines())
            elif resp.status_code in (401, 403):
                # Forbidden robots.txt: treat conservatively as disallowed.
                rp = None
            else:
                rp.parse([])
        except requests.RequestException:
            rp.parse([])
        if cache is not None:
            cache[origin] = rp

    if rp is None:
        return False
    return rp.can_fetch(user_agent, url)


def load_or_create_workbook(path: str | Path) -> openpyxl.Workbook:
    """Open an existing .xlsx workbook or create one with all standard tabs."""
    wb_path = Path(path)
    wb = openpyxl.load_workbook(wb_path) if wb_path.exists() else openpyxl.Workbook()
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) == 1 and wb["Sheet"].max_row == 1:
        wb.remove(wb["Sheet"])

    for sheet_name, cols in SHEET_SCHEMAS.items():
        if sheet_name not in wb.sheetnames:
            ws = wb.create_sheet(title=sheet_name)
            ws.append(cols)
        else:
            ws = wb[sheet_name]
            if ws.max_row == 0:
                ws.append(cols)
    return wb


def save_workbook_atomic(wb: openpyxl.Workbook, path: str | Path) -> None:
    """Create a .bak backup and atomically save the workbook. Raises PermissionError if locked."""
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists():
        bak_path = target.with_suffix(target.suffix + ".bak")
        shutil.copy2(target, bak_path)

    fd, tmp_name = tempfile.mkstemp(suffix=".xlsx", dir=str(target.parent))
    os.close(fd)
    try:
        wb.save(tmp_name)
        os.replace(tmp_name, target)
    except PermissionError as exc:
        if os.path.exists(tmp_name):
            os.remove(tmp_name)
        raise PermissionError(
            f"Cannot write '{target}' — close the workbook in Excel and re-run."
        ) from exc
    except Exception:
        if os.path.exists(tmp_name):
            os.remove(tmp_name)
        raise


def sheet_rows_as_dicts(ws: openpyxl.worksheet.worksheet.Worksheet, cols: list[str]) -> list[dict[str, str]]:
    """Read worksheet rows into a list of dicts keyed by cols."""
    rows: list[dict[str, str]] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not any(row):
            continue
        item = {}
        for idx, col in enumerate(cols):
            val = row[idx] if idx < len(row) and row[idx] is not None else ""
            item[col] = str(val)
        rows.append(item)
    return rows


def rewrite_sheet(ws: openpyxl.worksheet.worksheet.Worksheet, cols: list[str], rows: list[dict[str, object]]) -> None:
    """Replace worksheet contents with header + rows."""
    ws.delete_rows(1, ws.max_row + 1)
    ws.append(cols)
    for item in rows:
        ws.append([item.get(c, "") for c in cols])


FOREIGN_LOCAL_TLDS = (".ca", ".uk", ".de", ".fr", ".au", ".jp", ".eu", ".nl", ".se", ".sg")
FOREIGN_LOCAL_WORDS = (
    "waterloo", "canadian", "canada", "ontario", "toronto", "california",
    "texas", "michigan", "harvard", "stanford", "mit ", "oxford", "cambridge",
)
INDIA_WORDS = (
    "india", "pune", "bengaluru", "bangalore", "mumbai", "hyderabad",
    "delhi", "noida", "gurgaon", "gurugram", "chennai", "kolkata", "ahmedabad",
)


def classify_region_fit(domain: str, company: str = "") -> str:
    """Classify sponsor as 'india', 'foreign-local', or 'global-tech'."""
    d = domain.lower()
    text = f"{d} {company}".lower()
    if d.endswith((".in", ".co.in", ".ac.in", ".org.in")) or any(w in text for w in INDIA_WORDS):
        return "india"
    if d.endswith(FOREIGN_LOCAL_TLDS) or any(w in text for w in FOREIGN_LOCAL_WORDS):
        return "foreign-local"
    return "global-tech"


def fetch_html_requests(url: str, timeout: int = 15) -> str | None:
    """Fetch HTML via requests; return None on error or non-200."""
    try:
        resp = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=timeout)
        if resp.status_code == 200 and "text/html" in resp.headers.get("Content-Type", ""):
            return resp.text
    except requests.RequestException:
        pass
    return None


def fetch_html_playwright(url: str, timeout_ms: int = 25000) -> str | None:
    """Fetch rendered HTML using headless Chromium via Playwright."""
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        return None
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(user_agent=USER_AGENT)
            page = context.new_page()
            page.goto(url, wait_until="networkidle", timeout=timeout_ms)
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            page.wait_for_timeout(1200)
            html = page.content()
            browser.close()
            return html
    except Exception:
        return None
