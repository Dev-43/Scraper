"""Step C: Extract named contacts and domain emails from company websites via Firecrawl."""

from __future__ import annotations

import argparse
import os
import re
from datetime import datetime
from urllib.parse import urljoin

from bs4 import BeautifulSoup
from dotenv import load_dotenv

from scraper_common import (
    COMPANIES_COLS,
    CONTACTS_COLS,
    LOG_COLS,
    USER_AGENT,
    can_fetch,
    fetch_html_playwright,
    fetch_html_requests,
    load_or_create_workbook,
    polite_sleep,
    rewrite_sheet,
    save_workbook_atomic,
    sheet_rows_as_dicts,
)

PRIMARY_TITLE_RE = re.compile(
    r"\b(campus|university\s+relations|talent\s+acquisition|recruiter|recruiting|"
    r"hr|human\s+resources|developer\s+relations|devrel|community|marketing|partnerships)\b",
    re.I,
)
SECONDARY_TITLE_RE = re.compile(r"\b(founder|co-founder|ceo|chief\s+executive)\b", re.I)
NAME_RE = re.compile(r"^[A-Z][a-z]{1,20}(?:\s+[A-Z][a-z]{1,20}){1,2}$")
EMAIL_RE = re.compile(r"\b([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})\b")
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".ico")
GENERIC_PREFIXES = {"info", "contact", "hello", "support", "hr", "careers", "jobs", "team", "admin", "partnerships"}
NON_NAME_WORDS = {"enquire", "explore", "learn", "read", "contact", "join", "get", "view", "click", "apply", "submit"}


def classify_title(line: str) -> str | None:
    """Return 'primary', 'secondary', or None if line is not a target role."""
    if len(line) > 90:
        return None
    if PRIMARY_TITLE_RE.search(line):
        return "primary"
    if SECONDARY_TITLE_RE.search(line):
        return "secondary"
    return None


def extract_domain_emails(text: str, domain: str) -> list[str]:
    """Return unique emails belonging to domain, filtering out image filenames."""
    found: list[str] = []
    seen: set[str] = set()
    for match in EMAIL_RE.findall(text):
        email = match.lower()
        if email.endswith(IMAGE_EXTS):
            continue
        em_domain = email.split("@", 1)[1]
        if em_domain == domain or em_domain.endswith(f".{domain}"):
            if email not in seen:
                seen.add(email)
                found.append(email)
    return found


def detect_email_pattern(emails: list[str]) -> str | None:
    """Infer pattern ('first.last', 'first_last', 'first') only from a real personal email."""
    for email in emails:
        local = email.split("@", 1)[0]
        if local in GENERIC_PREFIXES:
            continue
        if "." in local and all(p.isalpha() for p in local.split(".", 1)):
            return "first.last"
        if "_" in local and all(p.isalpha() for p in local.split("_", 1)):
            return "first_last"
        if local.isalpha() and len(local) >= 3:
            return "first"
    return None


def apply_email_pattern(name: str, domain: str, pattern: str) -> str:
    """Build a guessed email from a proven domain pattern."""
    parts = [re.sub(r"[^a-z]", "", p.lower()) for p in name.split() if p]
    if not parts:
        return ""
    first = parts[0]
    last = parts[-1] if len(parts) > 1 else ""
    if pattern == "first.last" and last:
        return f"{first}.{last}@{domain}"
    if pattern == "first_last" and last:
        return f"{first}_{last}@{domain}"
    if pattern == "first":
        return f"{first}@{domain}"
    return ""


def extract_people_from_text(text: str) -> list[dict[str, str]]:
    """Heuristic extraction of (person_name, title, priority, needs_review) from page text."""
    lines = [ln.strip(" |•-–—\t") for ln in text.splitlines() if ln.strip()]
    people: list[dict[str, str]] = []
    seen_names: set[str] = set()

    for idx, line in enumerate(lines):
        priority = classify_title(line)
        if not priority:
            continue
        for neighbor_idx in (idx - 1, idx + 1):
            if 0 <= neighbor_idx < len(lines):
                cand = lines[neighbor_idx]
                if NAME_RE.match(cand) and cand.lower() not in seen_names:
                    if any(w in NON_NAME_WORDS for w in cand.lower().split()):
                        continue
                    seen_names.add(cand.lower())
                    people.append({
                        "person_name": cand,
                        "title": line,
                        "priority": priority,
                        "needs_review": "no" if len(cand.split()) == 2 else "yes",
                    })
                    break
    return people


def scrape_free_text(url: str) -> str:
    """Scrape page text via requests + Playwright fallback (0 Firecrawl credits)."""
    html = fetch_html_requests(url)
    if not html:
        html = fetch_html_playwright(url)
    if not html:
        return ""
    soup = BeautifulSoup(html, "html.parser")
    mailtos = [
        a["href"].split("mailto:", 1)[1].split("?")[0].strip()
        for a in soup.find_all("a", href=True)
        if a["href"].lower().startswith("mailto:")
    ]
    text = soup.get_text("\n", strip=True)
    if mailtos:
        text = "\n".join(mailtos) + "\n" + text
    return text


def scrape_with_firecrawl(app, url: str, use_ai: bool) -> str:
    """Scrape url as markdown/text using Firecrawl."""
    params = {"formats": ["markdown"]}
    if use_ai:
        params["formats"] = ["markdown", "extract"]
    res = app.scrape_url(url, params=params)
    if isinstance(res, dict):
        return res.get("markdown") or res.get("content") or ""
    return getattr(res, "markdown", None) or getattr(res, "content", None) or ""


def main() -> None:
    load_dotenv()
    parser = argparse.ArgumentParser(description="Find company contacts and emails via Firecrawl.")
    parser.add_argument("--in", dest="workbook", default="sponsors.xlsx", help="Input/output workbook")
    parser.add_argument("--limit", type=int, default=40, help="Max companies per run")
    parser.add_argument("--budget", type=int, default=900, help="Max Firecrawl credits per run")
    parser.add_argument("--paths", nargs="+", default=["/", "/contact", "/about", "/team", "/careers"])
    parser.add_argument("--ai", action="store_true", help="Enable AI extraction (+4 credits/page)")
    parser.add_argument("--free", action="store_true", help="Use free requests+Playwright instead of Firecrawl")
    parser.add_argument("--auto-keep", action="store_true", help="Include undecided non-foreign companies")
    parser.add_argument("--delay", type=float, default=1.0, help="Delay between requests (seconds)")
    args = parser.parse_args()

    api_key = os.getenv("FIRECRAWL_API_KEY", "").strip()
    use_free = args.free or not api_key
    app = None
    if not use_free:
        from firecrawl import FirecrawlApp
        app = FirecrawlApp(api_key=api_key)
    else:
        print("[mode] Running in FREE mode (requests + Playwright, 0 Firecrawl credits).", flush=True)

    wb = load_or_create_workbook(args.workbook)
    companies = sheet_rows_as_dicts(wb["Companies"], COMPANIES_COLS)
    contacts = sheet_rows_as_dicts(wb["Contacts"], CONTACTS_COLS)
    processed_domains = {c["domain"].lower() for c in contacts if c.get("domain")}

    targets = [
        c for c in companies
        if (
            c.get("decision", "").strip().lower() == "keep"
            or (args.auto_keep and not c.get("decision", "").strip() and c.get("region_fit") != "foreign-local")
        )
        and c.get("domain", "").lower() not in processed_domains
    ]
    if not targets:
        print("No matching unprocessed companies found.", flush=True)
        return

    credits_used = 0
    urls_ok = 0
    urls_failed = 0
    robots_cache: dict = {}
    started = datetime.now().isoformat(timespec="seconds")
    cost_per_page = 0 if use_free else (5 if args.ai else 1)

    for comp in targets[: args.limit]:
        if credits_used + cost_per_page > args.budget:
            print(f"[budget] Reached credit budget ({credits_used}/{args.budget}). Stopping.", flush=True)
            break

        domain = comp["domain"].lower()
        website = comp.get("website") or f"https://{domain}"
        print(f"[company] {comp['company']} ({domain})", flush=True)

        all_people: list[dict[str, str]] = []
        all_emails: list[str] = []
        source_page = ""

        for path in args.paths:
            if credits_used + cost_per_page > args.budget:
                break
            page_url = urljoin(website.rstrip("/") + "/", path.lstrip("/"))
            if not can_fetch(page_url, USER_AGENT, robots_cache):
                print(f"  [skip-robots] {page_url}", flush=True)
                continue
            try:
                text = scrape_free_text(page_url) if use_free else scrape_with_firecrawl(app, page_url, args.ai)
                credits_used += cost_per_page
                urls_ok += 1
            except Exception as exc:
                urls_failed += 1
                print(f"  [error] {page_url}: {exc}", flush=True)
                polite_sleep(args.delay)
                continue

            if text:
                if not source_page:
                    source_page = page_url
                all_people.extend(extract_people_from_text(text))
                for em in extract_domain_emails(text, domain):
                    if em not in all_emails:
                        all_emails.append(em)
            polite_sleep(args.delay)

        pattern = detect_email_pattern(all_emails)
        generic_emails = [e for e in all_emails if e.split("@", 1)[0] in GENERIC_PREFIXES]
        new_rows: list[dict[str, str]] = []

        for person in all_people:
            guessed = apply_email_pattern(person["person_name"], domain, pattern) if pattern else ""
            new_rows.append({
                "company": comp["company"],
                "domain": domain,
                "person_name": person["person_name"],
                "title": person["title"],
                "priority": person["priority"],
                "email": guessed,
                "email_status": "guessed" if guessed else "",
                "verify_status": "unverified",
                "verified_by": "",
                "verified_on": "",
                "source_page": source_page,
                "linkedin_url": "",
                "needs_review": person["needs_review"],
                "note": "",
            })

        personal_emails = [e for e in all_emails if e.split("@", 1)[0] not in GENERIC_PREFIXES]
        for em in personal_emails:
            if not any(r["email"] == em for r in new_rows):
                new_rows.append({
                    "company": comp["company"],
                    "domain": domain,
                    "person_name": "",
                    "title": "",
                    "priority": "primary",
                    "email": em,
                    "email_status": "found",
                    "verify_status": "unverified",
                    "verified_by": "",
                    "verified_on": "",
                    "source_page": source_page,
                    "linkedin_url": "",
                    "needs_review": "yes",
                    "note": "direct email found on site",
                })

        if not new_rows and generic_emails:
            new_rows.append({
                "company": comp["company"],
                "domain": domain,
                "person_name": "",
                "title": "",
                "priority": "secondary",
                "email": generic_emails[0],
                "email_status": "generic",
                "verify_status": "unverified",
                "verified_by": "",
                "verified_on": "",
                "source_page": source_page,
                "linkedin_url": "",
                "needs_review": "yes",
                "note": "generic inbox only: do manual LinkedIn search",
            })

        if not new_rows:
            new_rows.append({
                "company": comp["company"],
                "domain": domain,
                "person_name": "",
                "title": "",
                "priority": "",
                "email": "",
                "email_status": "",
                "verify_status": "unverified",
                "verified_by": "",
                "verified_on": "",
                "source_page": source_page,
                "linkedin_url": "",
                "needs_review": "no",
                "note": "nothing found: do manual LinkedIn search",
            })

        contacts.extend(new_rows)
        rewrite_sheet(wb["Contacts"], CONTACTS_COLS, contacts)
        save_workbook_atomic(wb, args.workbook)
        print(f"  -> saved {len(new_rows)} contact rows (credits used: {credits_used})", flush=True)

    log_rows = sheet_rows_as_dicts(wb["Log"], LOG_COLS)
    log_rows.append({
        "script": "firecrawl_contacts.py",
        "started": started,
        "finished": datetime.now().isoformat(timespec="seconds"),
        "urls_ok": str(urls_ok),
        "urls_failed": str(urls_failed),
        "credits_used": str(credits_used),
        "notes": f"total_contacts={len(contacts)}",
    })
    rewrite_sheet(wb["Log"], LOG_COLS, log_rows)
    save_workbook_atomic(wb, args.workbook)
    print(f"Done. Credits used: {credits_used}.", flush=True)


if __name__ == "__main__":
    main()
