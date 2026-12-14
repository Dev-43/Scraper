"""Step F: Merge teammates' sponsors_<name>.xlsx workbooks into master sponsors.xlsx."""

from __future__ import annotations

import argparse
from pathlib import Path

from scraper_common import (
    COMPANIES_COLS,
    CONTACTS_COLS,
    LOG_COLS,
    REJECTED_COLS,
    SOURCES_COLS,
    load_or_create_workbook,
    normalize_url,
    rewrite_sheet,
    save_workbook_atomic,
    sheet_rows_as_dicts,
)

VERIFY_RANK = {"valid": 3, "risky": 2, "invalid": 1, "unverified": 0, "": 0}


def merge_companies(all_rows: list[dict[str, str]]) -> list[dict[str, str]]:
    """Deduplicate Companies by domain and merge distinct sources/platforms."""
    merged: dict[str, dict[str, str]] = {}
    for row in all_rows:
        dom = row.get("domain", "").strip().lower()
        if not dom:
            continue
        if dom not in merged:
            merged[dom] = dict(row)
            continue

        cur = merged[dom]
        sources = {
            normalize_url(s)
            for s in (cur.get("sources", "") + " | " + row.get("sources", "")).split(" | ")
            if s.strip()
        }
        cur["sources"] = " | ".join(sorted(sources))
        cur["times_seen"] = str(max(len(sources), 1))

        plats = {
            p.strip()
            for p in (cur.get("platforms", "") + "," + row.get("platforms", "")).split(",")
            if p.strip()
        }
        cur["platforms"] = ", ".join(sorted(plats))
        if row.get("confidence") == "high":
            cur["confidence"] = "high"
        if not cur.get("category") and row.get("category"):
            cur["category"] = row["category"]
        if not cur.get("decision") and row.get("decision"):
            cur["decision"] = row["decision"]

    return sorted(merged.values(), key=lambda r: int(r.get("times_seen") or 0), reverse=True)


def merge_contacts(all_rows: list[dict[str, str]]) -> list[dict[str, str]]:
    """Deduplicate Contacts by email or (domain, lowercase name), preserving verified statuses."""
    merged: dict[str, dict[str, str]] = {}
    for row in all_rows:
        email = row.get("email", "").strip().lower()
        dom = row.get("domain", "").strip().lower()
        name = row.get("person_name", "").strip().lower()
        key = f"email:{email}" if email else f"person:{dom}:{name}"

        if key not in merged:
            merged[key] = dict(row)
            continue

        cur = merged[key]
        cur_rank = VERIFY_RANK.get(cur.get("verify_status", "").lower(), 0)
        new_rank = VERIFY_RANK.get(row.get("verify_status", "").lower(), 0)
        if new_rank > cur_rank:
            for field in ("verify_status", "verified_by", "verified_on"):
                cur[field] = row.get(field, cur.get(field, ""))

        for field in ("person_name", "title", "linkedin_url", "email", "email_status", "note"):
            if not cur.get(field) and row.get(field):
                cur[field] = row[field]

    return list(merged.values())


def main() -> None:
    parser = argparse.ArgumentParser(description="Merge teammate sponsor workbooks into master sponsors.xlsx.")
    parser.add_argument("inputs", nargs="+", help="Input .xlsx files to merge")
    parser.add_argument("--out", default="sponsors.xlsx", help="Master output workbook")
    args = parser.parse_args()

    companies_all: list[dict[str, str]] = []
    contacts_all: list[dict[str, str]] = []
    sources_by_url: dict[str, dict[str, str]] = {}
    rejected_by_dom: dict[str, dict[str, str]] = {}
    logs_all: list[dict[str, str]] = []

    for path_str in args.inputs:
        p = Path(path_str)
        if not p.exists():
            print(f"[warn] Skipping missing file: {p}", flush=True)
            continue
        wb = load_or_create_workbook(p)
        companies_all.extend(sheet_rows_as_dicts(wb["Companies"], COMPANIES_COLS))
        contacts_all.extend(sheet_rows_as_dicts(wb["Contacts"], CONTACTS_COLS))
        for s in sheet_rows_as_dicts(wb["Sources"], SOURCES_COLS):
            sources_by_url[normalize_url(s["url"])] = s
        for r in sheet_rows_as_dicts(wb["Rejected"], REJECTED_COLS):
            rejected_by_dom[r["domain"].lower()] = r
        logs_all.extend(sheet_rows_as_dicts(wb["Log"], LOG_COLS))

    master = load_or_create_workbook(args.out)
    merged_companies = merge_companies(companies_all)
    merged_contacts = merge_contacts(contacts_all)

    rewrite_sheet(master["Companies"], COMPANIES_COLS, merged_companies)
    rewrite_sheet(master["Contacts"], CONTACTS_COLS, merged_contacts)
    rewrite_sheet(master["Sources"], SOURCES_COLS, list(sources_by_url.values()))
    rewrite_sheet(master["Rejected"], REJECTED_COLS, list(rejected_by_dom.values()))
    rewrite_sheet(master["Log"], LOG_COLS, logs_all)

    save_workbook_atomic(master, args.out)
    print(
        f"Merged into {args.out}: {len(merged_companies)} companies, {len(merged_contacts)} contacts.",
        flush=True,
    )


if __name__ == "__main__":
    main()
