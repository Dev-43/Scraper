"""Step B: Scrape sponsor sections into sponsors.xlsx with 4-tier fallback and domain deduplication."""

from __future__ import annotations

import argparse
import os
import re
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup
from dotenv import load_dotenv

from scraper_common import (
    COMPANIES_COLS,
    LOG_COLS,
    REJECTED_COLS,
    SOURCES_COLS,
    USER_AGENT,
    can_fetch,
    extract_registered_domain,
    is_skipped_domain,
    load_lines_file,
    load_or_create_workbook,
    normalize_url,
    polite_sleep,
    rewrite_sheet,
    save_workbook_atomic,
    sheet_rows_as_dicts,
    today_str,
)

SPONSOR_SECTION_RE = re.compile(r"sponsor|partner|supported\s+by|powered\s+by|backed\s+by", re.I)


def fetch_tier1_requests(url: str, timeout: int = 15) -> str | None:
    """Tier 1: static HTML fetch."""
    try:
        resp = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=timeout)
        if resp.status_code == 200 and "text/html" in resp.headers.get("Content-Type", ""):
            return resp.text
    except requests.RequestException:
        pass
    return None


def fetch_tier2_playwright(url: str, timeout_ms: int = 25000) -> str | None:
    """Tier 2: headless Chromium render for JS-heavy pages."""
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


def fetch_tier3_firecrawl(url: str, api_key: str) -> str | None:
    """Tier 3: Firecrawl fallback (uses 1 credit)."""
    try:
        from firecrawl import FirecrawlApp
    except ImportError:
        return None
    try:
        app = FirecrawlApp(api_key=api_key)
        res = app.scrape_url(url, params={"formats": ["html"]})
        if isinstance(res, dict):
            return res.get("html") or res.get("content")
        return getattr(res, "html", None)
    except Exception as exc:
        print(f"  [firecrawl error] {url}: {exc}", flush=True)
        return None


def _in_sponsor_section(tag) -> bool:
    """Check if tag or its ancestors/preceding heading indicate a sponsors/partners section."""
    for parent in tag.parents:
        if parent is None:
            break
        attrs = " ".join(
            [str(parent.get("id", "")), " ".join(parent.get("class", []) or [])]
        )
        if SPONSOR_SECTION_RE.search(attrs):
            return True
        heading = parent.find(["h1", "h2", "h3", "h4"])
        if heading and SPONSOR_SECTION_RE.search(heading.get_text(" ", strip=True)):
            return True
    return False


def extract_sponsors_from_html(
    html: str, page_url: str, skip_domains: set[str]
) -> list[dict[str, str]]:
    """Extract candidate sponsor companies from HTML."""
    soup = BeautifulSoup(html, "html.parser")
    page_domain = extract_registered_domain(page_url)
    found: dict[str, dict[str, str]] = {}

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith(("#", "mailto:", "javascript:", "tel:")):
            continue
        abs_url = urljoin(page_url, href)
        parsed = urlparse(abs_url)
        if parsed.scheme not in ("http", "https"):
            continue
        domain = extract_registered_domain(abs_url)
        if not domain or domain == page_domain or is_skipped_domain(domain, skip_domains):
            continue

        confidence = "high" if _in_sponsor_section(a) else "low"
        img = a.find("img")
        name = ""
        if img and img.get("alt"):
            name = img["alt"].strip()
        if not name:
            name = (a.get("title") or a.get_text(" ", strip=True) or "").strip()
        if not name or len(name) > 60:
            name = domain.split(".")[0].capitalize()

        website = f"https://{domain}"
        existing = found.get(domain)
        if existing is None or (existing["confidence"] == "low" and confidence == "high"):
            found[domain] = {
                "company": name,
                "website": website,
                "domain": domain,
                "confidence": confidence,
            }

    return list(found.values())


def clean_rejected_rows(wb) -> int:
    """Move Companies rows marked decision=delete into Rejected and remove them."""
    companies = sheet_rows_as_dicts(wb["Companies"], COMPANIES_COLS)
    rejected = sheet_rows_as_dicts(wb["Rejected"], REJECTED_COLS)
    rejected_domains = {r["domain"].lower() for r in rejected}

    kept: list[dict[str, str]] = []
    removed = 0
    for row in companies:
        if row.get("decision", "").strip().lower() == "delete":
            dom = row["domain"].lower()
            if dom and dom not in rejected_domains:
                rejected.append({"domain": dom, "reason": "human_review_delete", "date": today_str()})
                rejected_domains.add(dom)
            removed += 1
        else:
            kept.append(row)

    rewrite_sheet(wb["Companies"], COMPANIES_COLS, kept)
    rewrite_sheet(wb["Rejected"], REJECTED_COLS, rejected)
    return removed


def main() -> None:
    load_dotenv()
    parser = argparse.ArgumentParser(description="Scrape hackathon pages for sponsor companies.")
    parser.add_argument("--urls", default="discovered_urls.txt", help="Input URL file")
    parser.add_argument("--extra-urls", default="hackathon_urls.txt", help="Optional extra URL file")
    parser.add_argument("--out", default="sponsors.xlsx", help="Output Excel workbook")
    parser.add_argument("--delay", type=float, default=2.0, help="Base delay between requests")
    parser.add_argument("--fallback-budget", type=int, default=30, help="Max Firecrawl credits for fallback")
    parser.add_argument("--clean", action="store_true", help="Move decision=delete rows to Rejected and exit")
    args = parser.parse_args()

    wb = load_or_create_workbook(args.out)

    if args.clean:
        removed = clean_rejected_rows(wb)
        save_workbook_atomic(wb, args.out)
        print(f"Cleaned {removed} deleted rows into Rejected tab of {args.out}.", flush=True)
        return

    raw_urls = load_lines_file(args.urls) + load_lines_file(args.extra_urls)
    urls: list[str] = []
    seen_input: set[str] = set()
    for u in raw_urls:
        norm = normalize_url(u)
        if norm and norm not in seen_input:
            seen_input.add(norm)
            urls.append(norm)

    if not urls:
        print("No URLs to scrape. Run auto_discover.py or add URLs to hackathon_urls.txt.", flush=True)
        return

    skip_domains = set(load_lines_file("skip_domains.txt"))
    sources_rows = sheet_rows_as_dicts(wb["Sources"], SOURCES_COLS)
    scraped_urls = {normalize_url(r["url"]) for r in sources_rows}
    rejected_domains = {r["domain"].lower() for r in sheet_rows_as_dicts(wb["Rejected"], REJECTED_COLS)}

    companies_list = sheet_rows_as_dicts(wb["Companies"], COMPANIES_COLS)
    companies_by_domain = {c["domain"].lower(): c for c in companies_list if c.get("domain")}

    firecrawl_key = os.getenv("FIRECRAWL_API_KEY", "").strip()
    credits_used = 0
    urls_ok = 0
    urls_failed = 0
    blocked: list[str] = []
    robots_cache: dict = {}
    started = datetime.now().isoformat(timespec="seconds")

    for url in urls:
        if url in scraped_urls:
            continue

        platform = extract_registered_domain(url)
        if not can_fetch(url, USER_AGENT, robots_cache):
            print(f"[skip-robots] {url}", flush=True)
            sources_rows.append({
                "url": url, "platform": platform, "tier_used": "0",
                "status": "skipped-robots", "companies_found": "0", "date": today_str(),
            })
            scraped_urls.add(url)
            continue

        print(f"[scrape] {url}", flush=True)
        tier_used = "1"
        html = fetch_tier1_requests(url)
        candidates = extract_sponsors_from_html(html, url, skip_domains) if html else []

        if not candidates:
            tier_used = "2"
            html = fetch_tier2_playwright(url)
            candidates = extract_sponsors_from_html(html, url, skip_domains) if html else []

        if not candidates and firecrawl_key and credits_used < args.fallback_budget:
            tier_used = "3"
            html = fetch_tier3_firecrawl(url, firecrawl_key)
            credits_used += 1
            candidates = extract_sponsors_from_html(html, url, skip_domains) if html else []

        if not candidates:
            urls_failed += 1
            blocked.append(url)
            sources_rows.append({
                "url": url, "platform": platform, "tier_used": "4",
                "status": "blocked", "companies_found": "0", "date": today_str(),
            })
            print(f"  -> blocked/empty, logged to blocked_urls.txt", flush=True)
        else:
            urls_ok += 1
            added_count = 0
            for item in candidates:
                dom = item["domain"].lower()
                if dom in rejected_domains:
                    continue
                if dom in companies_by_domain:
                    rec = companies_by_domain[dom]
                    existing_sources = [s.strip() for s in rec["sources"].split(" | ") if s.strip()]
                    if url not in existing_sources:
                        existing_sources.append(url)
                        rec["times_seen"] = str(int(rec.get("times_seen") or 1) + 1)
                    rec["sources"] = " | ".join(existing_sources)
                    existing_plats = {p.strip() for p in rec["platforms"].split(",") if p.strip()}
                    existing_plats.add(platform)
                    rec["platforms"] = ", ".join(sorted(existing_plats))
                    rec["last_seen"] = today_str()
                    if item["confidence"] == "high":
                        rec["confidence"] = "high"
                else:
                    companies_by_domain[dom] = {
                        "company": item["company"],
                        "website": item["website"],
                        "domain": dom,
                        "times_seen": "1",
                        "first_seen": today_str(),
                        "last_seen": today_str(),
                        "confidence": item["confidence"],
                        "platforms": platform,
                        "sources": url,
                        "category": "",
                        "decision": "",
                    }
                added_count += 1

            sources_rows.append({
                "url": url, "platform": platform, "tier_used": tier_used,
                "status": "ok", "companies_found": str(added_count), "date": today_str(),
            })
            print(f"  -> tier {tier_used}: {added_count} companies", flush=True)

        scraped_urls.add(url)
        polite_sleep(args.delay)

    if blocked:
        existing_blocked = set(load_lines_file("blocked_urls.txt"))
        merged_blocked = sorted(existing_blocked | set(blocked))
        Path("blocked_urls.txt").write_text("\n".join(merged_blocked) + "\n", encoding="utf-8")

    sorted_companies = sorted(
        companies_by_domain.values(),
        key=lambda r: int(r.get("times_seen") or 0),
        reverse=True,
    )
    rewrite_sheet(wb["Companies"], COMPANIES_COLS, sorted_companies)
    rewrite_sheet(wb["Sources"], SOURCES_COLS, sources_rows)

    log_rows = sheet_rows_as_dicts(wb["Log"], LOG_COLS)
    log_rows.append({
        "script": "sponsor_scraper.py",
        "started": started,
        "finished": datetime.now().isoformat(timespec="seconds"),
        "urls_ok": str(urls_ok),
        "urls_failed": str(urls_failed),
        "credits_used": str(credits_used),
        "notes": f"total_companies={len(sorted_companies)}",
    })
    rewrite_sheet(wb["Log"], LOG_COLS, log_rows)

    save_workbook_atomic(wb, args.out)
    print(f"Done. Saved {len(sorted_companies)} companies to {args.out}.", flush=True)


if __name__ == "__main__":
    main()
