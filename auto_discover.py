"""Step A: Auto-discover hackathon event and sponsor URLs from main platform domains."""

from __future__ import annotations

import argparse
import re
from pathlib import Path
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup

from scraper_common import (
    SOURCES_COLS,
    USER_AGENT,
    can_fetch,
    extract_registered_domain,
    load_lines_file,
    load_or_create_workbook,
    normalize_url,
    polite_sleep,
    sheet_rows_as_dicts,
)

# Per-platform discovery rules: listing paths and regex for individual event URLs.
PLATFORM_RULES: dict[str, dict] = {
    "devpost.com": {
        "listings": ["https://devpost.com/hackathons"],
        "event_re": re.compile(r"^https?://(?!help\.|info\.|support\.|blog\.|www\.)[a-z0-9-]+\.devpost\.com/?$"),
        "needs_js": True,
    },
    "mlh.io": {
        "listings": [
            "https://mlh.io/seasons/2026/events",
            "https://mlh.io/seasons/2025/events",
            "https://mlh.io/seasons/2024/events",
        ],
        "event_re": re.compile(r"^https?://(?!(?:www\.|sponsor\.)?mlh\.com|dev\.to|mlh\.io)[a-z0-9.-]+\.[a-z]{2,}"),
        "needs_js": False,
    },
    "devfolio.co": {
        "listings": ["https://devfolio.co/hackathons"],
        "event_re": re.compile(r"^https?://[a-z0-9-]+\.devfolio\.co/?$"),
        "needs_js": True,
    },
    "unstop.com": {
        "listings": ["https://unstop.com/hackathons"],
        "event_re": re.compile(r"^https?://unstop\.com/hackathons/[a-z0-9-]+"),
        "needs_js": True,
    },
    "hack2skill.com": {
        "listings": ["https://hack2skill.com/hackathons"],
        "event_re": re.compile(r"^https?://(?:www\.)?hack2skill\.com/hack/[a-z0-9-]+"),
        "needs_js": True,
    },
    "hackerearth.com": {
        "listings": ["https://www.hackerearth.com/challenges/hackathon/"],
        "event_re": re.compile(r"^https?://(?:www\.)?hackerearth\.com/challenges/hackathon/[a-z0-9-]+"),
        "needs_js": True,
    },
    "dorahacks.io": {
        "listings": ["https://dorahacks.io/hackathon"],
        "event_re": re.compile(r"^https?://dorahacks\.io/hackathon/[a-z0-9-]+"),
        "needs_js": True,
    },
    "ethglobal.com": {
        "listings": ["https://ethglobal.com/events"],
        "event_re": re.compile(r"^https?://ethglobal\.com/events/[a-z0-9-]+"),
        "needs_js": False,
    },
    "techgig.com": {
        "listings": ["https://www.techgig.com/hackathon"],
        "event_re": re.compile(r"^https?://(?:www\.)?techgig\.com/(?:hackathon|challenge)/[a-z0-9-]+"),
        "needs_js": False,
    },
}

LISTING_KEYWORDS = ("hackathon", "hackathons", "event", "events", "sponsor", "sponsors", "partner", "partners")
YEAR_RE = re.compile(r"\b(20\d{2})\b")


def fetch_html_requests(url: str, timeout: int = 15) -> str | None:
    """Fetch HTML via requests; return None on error or non-200."""
    try:
        resp = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=timeout)
        if resp.status_code == 200 and "text/html" in resp.headers.get("Content-Type", ""):
            return resp.text
        print(f"  [http {resp.status_code}] {url}", flush=True)
    except requests.RequestException as exc:
        print(f"  [req error] {url}: {exc}", flush=True)
    return None


def fetch_html_playwright(url: str, timeout_ms: int = 25000) -> str | None:
    """Fetch rendered HTML using headless Chromium via Playwright."""
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("  [warn] playwright not installed; run `playwright install chromium`", flush=True)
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
    except Exception as exc:
        print(f"  [playwright error] {url}: {exc}", flush=True)
        return None


def extract_links(html: str, base_url: str) -> list[tuple[str, str]]:
    """Return list of (normalized_url, anchor_text) from HTML."""
    soup = BeautifulSoup(html, "html.parser")
    results: list[tuple[str, str]] = []
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith(("#", "mailto:", "javascript:", "tel:")):
            continue
        abs_url = normalize_url(urljoin(base_url, href))
        if abs_url:
            results.append((abs_url, a.get_text(" ", strip=True)))
    return results


def is_too_old(text: str, url: str, since_year: int) -> bool:
    """Return True only if an explicit year < since_year is found and no >= since_year is present."""
    years = [int(y) for y in YEAR_RE.findall(f"{url} {text}")]
    if not years:
        return False
    return max(years) < since_year


def discover_platform(
    domain: str,
    limit: int,
    since_year: int,
    delay: float,
    robots_cache: dict,
) -> tuple[list[str], int, str]:
    """Discover event/sponsor URLs for a single platform domain."""
    rule = PLATFORM_RULES.get(domain)
    listings = rule["listings"] if rule else [f"https://{domain}"]
    event_re = rule["event_re"] if rule else None
    needs_js = rule["needs_js"] if rule else False

    found: list[str] = []
    seen: set[str] = set()
    pages_visited = 0

    for listing_url in listings:
        if len(found) >= limit:
            break
        if not can_fetch(listing_url, USER_AGENT, robots_cache):
            print(f"[skip-robots] {listing_url}", flush=True)
            return [], pages_visited, "skipped-robots"

        print(f"[discover] {domain} -> {listing_url}", flush=True)
        html = None if needs_js else fetch_html_requests(listing_url)
        if not html:
            html = fetch_html_playwright(listing_url)
        pages_visited += 1
        polite_sleep(delay)

        if not html:
            continue

        links = extract_links(html, listing_url)
        for url, text in links:
            if len(found) >= limit:
                break
            if url in seen or is_too_old(text, url, since_year):
                continue

            if event_re is not None:
                if event_re.match(url):
                    seen.add(url)
                    found.append(url)
            else:
                # Generic fallback for college fest domains: keep sponsor/event subpages.
                if extract_registered_domain(url) == domain and any(
                    kw in url.lower() or kw in text.lower() for kw in LISTING_KEYWORDS
                ):
                    seen.add(url)
                    found.append(url)

    if not found and pages_visited > 0:
        status = "needs rule" if rule is None else "blocked"
    elif not found:
        status = "blocked"
    else:
        status = "ok"

    return found, pages_visited, status


def main() -> None:
    parser = argparse.ArgumentParser(description="Auto-discover hackathon URLs from platforms.txt.")
    parser.add_argument("--platforms", default="platforms.txt", help="Main platform domains file")
    parser.add_argument("--limit-per-platform", type=int, default=40, help="Max events per platform")
    parser.add_argument("--since", type=int, default=2023, help="Ignore events older than this year")
    parser.add_argument("--delay", type=float, default=3.0, help="Base delay between requests (seconds)")
    parser.add_argument("--out", default="discovered_urls.txt", help="Output URL list")
    parser.add_argument("--report", default="discovery_report.txt", help="Discovery report output")
    parser.add_argument("--workbook", default="sponsors.xlsx", help="Optional workbook to skip already-scraped URLs")
    args = parser.parse_args()

    platforms = [extract_registered_domain(p) for p in load_lines_file(args.platforms)]
    platforms = [p for p in platforms if p]
    if not platforms:
        print(f"No platforms found in {args.platforms}.", flush=True)
        return

    already_scraped: set[str] = set()
    wb_path = Path(args.workbook)
    if wb_path.exists():
        wb = load_or_create_workbook(wb_path)
        for row in sheet_rows_as_dicts(wb["Sources"], SOURCES_COLS):
            already_scraped.add(normalize_url(row["url"]))

    robots_cache: dict = {}
    all_urls: list[str] = []
    seen_all: set[str] = set()
    report_lines = ["platform | listing_pages_visited | events_found | status"]

    for domain in platforms:
        urls, visited, status = discover_platform(
            domain, args.limit_per_platform, args.since, args.delay, robots_cache
        )
        added = 0
        for u in urls:
            if u not in seen_all and u not in already_scraped:
                seen_all.add(u)
                all_urls.append(u)
                added += 1
        report_lines.append(f"{domain} | {visited} | {added} | {status}")
        print(f"[summary] {domain}: {added} new URLs ({status})", flush=True)

    Path(args.out).write_text("\n".join(all_urls) + ("\n" if all_urls else ""), encoding="utf-8")
    Path(args.report).write_text("\n".join(report_lines) + "\n", encoding="utf-8")
    print(f"Done. Wrote {len(all_urls)} URLs to {args.out} and report to {args.report}.", flush=True)


if __name__ == "__main__":
    main()
