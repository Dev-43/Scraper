# Sponsor Lead Collection Plan v3: ACM Hackathon

**Goal:** build and verify a workbook (`sponsors.xlsx`) of **regular and past hackathon sponsors** and **named people** (not generic inboxes) with verified emails.

**Phase 1 is only building and verifying the list. Phase 2 (outreach) starts only after the list is verified.** No emails are drafted or sent before that.

This version builds on v2. **The seed-URL file is gone: discovery now starts only from the main platform URLs** (for example `devpost.com`) and finds the rest on its own. Section 15 lists what changed.

---

## 1. Decisions

| Topic | Decision |
|---|---|
| Organisation | **ACM** (AISSMS IOIT). Use "ACM" in every email, the `USER_AGENT`, and all sending rules |
| Priority | List first, outreach later |
| Who to contact | Named staff who reply: campus hiring, university relations, talent acquisition, HR, developer relations, community, marketing, partnerships. Founders/CEOs only for small companies |
| Language and output | Python. One Excel workbook per person (`sponsors_<name>.xlsx`), merged into a master `sponsors.xlsx` (see section 9) |
| Finding hackathons | **Fully automatic from main platform URLs only** (`platforms.txt`, for example `devpost.com`). The script finds listing pages, then event pages, then sponsor sections by itself. No hand-fed hackathon URLs and **no search-engine scraping** |
| Scraping tiers | (1) `requests` -> (2) Playwright -> (3) Firecrawl **only** for pages Playwright could not load -> (4) log to `blocked_urls.txt` for manual collection |
| robots.txt and terms | Checked in **every** tier. If a site disallows or its terms forbid scraping, **skip it in all tiers**. Firecrawl is never a way around a "no" |
| Firecrawl credits | Mainly for company contact pages (Step C). Sponsor-page fallback has its own small credit cap |
| LinkedIn | Manual only, split across teammates. No automated scraping |
| Emails | Found on site, or guessed from a proven pattern, then verified. Only `valid` moves to Phase 2 |
| Volume target | 150 to 300 well-matched verified contacts. Quality over volume |

---

## 2. Pipeline

### Phase 1: build the list (now)

```
[Step 0] Pilot + platform check   -> read each platform's robots/terms, run a tiny test
      |
[Step A] auto_discover.py         -> starts from main platform URLs in platforms.txt, finds listing
      |                              pages and event pages by itself -> discovered_urls.txt
[Step B] sponsor_scraper.py       -> sponsors into [Companies] tab (dedupe by domain,
      |                              times_seen = distinct hackathon URLs)
      |   (human pass: mark rows keep / delete; deleted domains go to [Rejected] and never return)
[Step C] firecrawl_contacts.py    -> people + emails into [Contacts] tab
      |
      +--> "nothing found" rows --> [Step D] manual LinkedIn (teammates)
      |
[Step E] verify emails            -> valid / risky / invalid
      |
[Step F] merge teammate files     -> master sponsors.xlsx, final review, freeze the list
```

### Phase 2: outreach (later)

```
[Step G] tier the verified leads -> small daily batches from the ACM email -> track -> follow up once
```

---

## 3. Files

| File | Purpose |
|---|---|
| `auto_discover.py` | Starts from the main platform URLs, finds hackathon listing, event and sponsor pages, writes `discovered_urls.txt` and a discovery report |
| `sponsor_scraper.py` | Scrapes sponsor sections, writes the `Companies` tab |
| `firecrawl_contacts.py` | Finds people/emails on company sites, writes the `Contacts` tab |
| `merge_sponsors.py` | Combines teammates' workbooks into the master `sponsors.xlsx`, deduplicating |
| `skip_domains.txt` | Editable list of domains that are never sponsors (socials, platforms, tools, your own college) |
| `platforms.txt` | **The only input to Step A**: main site URLs, one per line (only platforms approved in Step 0) |
| `blocked_urls.txt` | Generated: pages no tier could load or that need a manual look |
| `sponsors_<name>.xlsx` | One workbook per person (their slice of the work) |
| `sponsors.xlsx` | Master workbook after merging |
| `requirements.txt` | `requests`, `beautifulsoup4`, `openpyxl`, `playwright`, `firecrawl-py`, `python-dotenv` (optional: `dnspython`) |
| `.env` | Holds `FIRECRAWL_API_KEY` |

---

## 4. One-time setup (each teammate)

1. Install Python 3.10 or newer.
2. Put all files in one folder and open a terminal there.
3. Create a virtual environment:
   ```
   python -m venv venv
   venv\Scripts\activate        # Windows
   source venv/bin/activate     # Mac/Linux
   ```
4. Install dependencies and the browser:
   ```
   pip install -r requirements.txt
   playwright install chromium
   ```
5. Create a free Firecrawl account and make a `.env` file:
   ```
   FIRECRAWL_API_KEY=fc-xxxxxxxxxxxxxxxx
   ```
   Step C **needs** this key. Step B uses it only for the fallback tier.
6. Set a real ACM contact email in the `USER_AGENT` of **every** script (`auto_discover.py`, `sponsor_scraper.py`, and any script that fetches pages), for example: `ACM-AISSMS-IOIT-SponsorResearch/1.0 (contact: your-email)`.
7. Create `.gitignore` with at least:
   ```
   .env
   venv/
   *.xlsx
   blocked_urls.txt
   ```
8. **Never put `.env` or any workbook in a public GitHub repo.** The workbooks contain people's names and emails.
9. Agree who does which slice (section 9) before anyone runs anything.

---

## 5. Step 0: Pilot and platform check (do this first)

Do not scale anything until this passes.

### 5.1 Platform check

For each platform you plan to use, one person opens its `robots.txt` (`https://site.com/robots.txt`) and its terms of use, and records the result in a small table in the team doc:

| Platform | robots.txt allows listing/event pages? | Terms forbid automated access? | Decision (use / manual only / skip) | Checked by, date |
|---|---|---|---|---|

Candidates to check: Devpost, MLH, Devfolio, Unstop, Hack2skill, HackerEarth, HackerRank, DoraHacks, ETHGlobal, TechGig, and Pune/Indian college fest sites. If terms forbid scraping, mark **manual only** and leave that platform out of `platforms.txt`: a teammate copies the sponsor names from its events by hand straight into the `Companies` tab (source = that platform). For a few dozen events this takes less time than fighting an anti-bot wall.

### 5.2 Pilot run

1. Put only 2 or 3 approved platforms in `platforms.txt` (one mostly static, one JavaScript-heavy).
2. Run Step A with `--limit-per-platform 5` and check that the discovered URLs are real hackathon event pages. Then run Step B on them and open the workbook. Check that the companies are real and the names look right.
3. Pick 3 companies from the result and run Step C with `--limit 3`. Check the people, titles and emails against the real websites.
4. Fix any parsing problems **before** the full run. Only then scale up.

---

## 6. Step A: Find hackathons automatically (no seed URLs)

### 6.1 The only input: `platforms.txt`

Main site URLs only, one per line, and only platforms marked **use** in Step 0:

```
devpost.com
mlh.io
devfolio.co
unstop.com
hack2skill.com
hackerearth.com
dorahacks.io
ethglobal.com
techgig.com
```

A college fest's main site can be added the same way if you want it covered. You never list individual hackathons.

### 6.2 How it finds everything by itself (three levels)

1. **Platform level.** Open the main URL (`requests` first, Playwright if the page needs JavaScript) after checking `robots.txt`. Find the hackathon listing pages: links whose URL or text mentions hackathons, events, competitions, challenges, past or completed events, archive. If `robots.txt` points to a sitemap, use it as a free list of pages.
2. **Listing level.** Walk the listing pages by following pagination or scrolling (capped), and collect the links that point to individual hackathon events.
3. **Event level.** On each event page, find the sponsors/partners section. If the event has a separate sponsors, partners or prizes page or tab, add that URL as well. All of these go to `discovered_urls.txt` for Step B.

### 6.3 Per-platform rules (small one-time setup)

Every platform lays out its pages differently, so each one gets a small rule inside the script: where its listing pages are and what an event URL looks like. A generic heuristic is the first attempt (it looks for repeated link patterns on a listing page). If it can't work out a platform, the script does **not** guess: it marks that platform `needs rule` in the discovery report so someone can add the rule or switch the platform to manual-only. Plan for roughly 10 to 20 minutes of tuning per platform the first time.

### 6.4 Limits and politeness

| Option | Default | Meaning |
|---|---|---|
| `--platforms` | `platforms.txt` | The main-URL list |
| `--limit-per-platform` | `40` | Max events collected per platform per run |
| `--max-listing-pages` | `10` | Max listing pages walked per platform |
| `--since` | `2023` | Ignore events older than this year, when the page shows a date. Undated events are kept and flagged |
| `--delay` | `3.0` | Base seconds between requests, plus random jitter |
| `--out` | `discovered_urls.txt` | Output list |

- One page at a time and one browser at a time.
- `robots.txt` is checked for every platform and every page. If disallowed, that part is skipped.
- **No search engines** (Google, Bing and similar) and **no Firecrawl** in this step. Discovery stays free; Firecrawl credits are for Step B's fallback and Step C.

### 6.5 Output rules

- `discovered_urls.txt`: one URL per line, **normalised** (lowercase host, tracking parameters and `#fragments` removed, trailing slash removed), so one event never appears twice.
- Skip URLs already scraped in earlier runs (recorded in the `Sources` tab, section 7.4).
- A discovery report (`discovery_report.txt` or a `Discovery` tab) with one row per platform: `platform | listing pages visited | events found | status`, where status is `ok`, `needs rule`, `blocked` or `skipped-robots`. Check it after every run.

### 6.6 Run

```
python auto_discover.py --platforms platforms.txt --limit-per-platform 40 --since 2023 --out discovered_urls.txt
```

---

## 7. Step B: Collect sponsors into the workbook

### 7.1 Run

```
python sponsor_scraper.py --urls discovered_urls.txt --out sponsors_<yourname>.xlsx
```

| Option | Default | Meaning |
|---|---|---|
| `--urls` | `discovered_urls.txt` | Input URLs |
| `--out` | `sponsors_<name>.xlsx` | Your workbook |
| `--delay` | `2.0` | Base seconds between requests (add small random jitter) |
| `--fallback-budget` | `30` | Max Firecrawl credits to spend on pages Playwright could not load. `0` turns the fallback off |
| `--retries` | `2` | Retries per page with a growing wait |

### 7.2 Scraping tiers (per URL)

| Tier | Method | Cost | When |
|---|---|---|---|
| 0 | robots.txt check | free | Always first. If disallowed: log as `skipped-robots`, **stop for this URL (no other tier)** |
| 1 | `requests` + BeautifulSoup | free | Every URL |
| 2 | Playwright (headless Chromium) | free | Only if tier 1 fails or finds no sponsor links. Wait for the page to settle and scroll to load lazy sponsor logos. One page at a time |
| 3 | Firecrawl | credits | Only if Playwright failed or was blocked **and** terms/robots allow it **and** the fallback budget is left |
| 4 | `blocked_urls.txt` | free | Everything else. A teammate checks these by hand |

Rules that apply to every tier:

- Identify yourself with the `USER_AGENT`.
- Respect delays; no parallel requests to the same site.
- Set timeouts so one stuck page never freezes a run.
- A failure on one URL never stops the run: log it and continue.

### 7.3 What it extracts

- External links inside sections that look like **Sponsors / Partners / Supported by** (`confidence = high`); other external links on the page are `low`.
- Company name from the logo's alt text, link title or link text. Domain from the link, reduced to the registered domain so `www.acme.com` and `careers.acme.com` become one company.
- It ignores everything in `skip_domains.txt` and the page's own domain.
- It records the platform (devpost, unstop, and so on) and the exact page URL.

### 7.4 Workbook tabs and columns

**`Companies`**

`company | website | domain | times_seen | first_seen | last_seen | confidence | platforms | sources | category | decision`

- `times_seen` = the number of **distinct hackathon page URLs** (normalised) that listed the company. Re-running the same URL never increases it.
- `sources` = those URLs, separated by ` | `.
- `category` and `decision` are filled by the human pass (below).

**`Sources`** (one row per URL ever scraped): `url | platform | tier_used | status | companies_found | date`

**`Rejected`**: `domain | reason | date`. A domain here is never added again.

**`Log`**: one row per run: `script | started | finished | urls_ok | urls_failed | credits_used | notes`.

### 7.5 Human pass (required)

Open the workbook and, for each row in `Companies`, set `decision` to `keep` or `delete`. Then **run the scraper's clean step** (or move deleted domains to `Rejected`) so that deleted rows are removed and **do not come back on the next run**. Also:

- Delete non-companies (tools, news sites, colleges, random links).
- Delete clear bad fits (no link to students, freshers or tech).
- Sort by `times_seen` (highest first). `times_seen >= 2` means a regular sponsor and a top-priority target.
- Fill `category` (cloud, dev tools, ed-tech, IT services, product company, startup, local brand, etc.).

---

## 8. Step C: Find people and emails (Firecrawl)

### 8.1 Run

Test first:
```
python firecrawl_contacts.py --in sponsors_<yourname>.xlsx --limit 3
```
Real run:
```
python firecrawl_contacts.py --in sponsors_<yourname>.xlsx --limit 40 --budget 900
```

| Option | Default | Meaning |
|---|---|---|
| `--in` | your workbook | Reads `Companies` rows with `decision = keep`, writes to `Contacts` |
| `--limit` | `40` | Max companies per run |
| `--budget` | `900` | Stop when this many credits are used |
| `--paths` | `/team /about /contact /careers` | Pages to try per site |
| `--ai` | off | AI extraction. More accurate but costs extra credits per page. Use only for tier-1 companies |
| `--delay` | `1.0` | Seconds between requests |

### 8.2 What it does per company

1. Checks the company's `robots.txt`; skips disallowed paths.
2. Scrapes each path with Firecrawl as text.
3. **Finds people**: a line with a relevant job title next to a line that looks like a name. Sets `priority = primary` for campus/HR/talent/devrel/community/marketing/partnerships and `secondary` for founder/CEO.
4. **Finds emails**: only addresses on the company's own domain; ignores image filenames and the like.
5. **Guesses emails** only if at least one real personal email at that domain proves the pattern (for example `first.last@`). Marks them `guessed`. No proven pattern means no guess.
6. Marks generic inboxes (`info@`, `hr@`, `careers@`) as `generic` (fallback only).
7. Writes rows **immediately** so nothing is lost if the run stops. Skips companies already in `Contacts`, so it is safe to resume.
8. If nothing is found, writes one row with `note = nothing found: do manual LinkedIn search`.
9. Adds a `Log` row with credits used.

### 8.3 `Contacts` tab columns

`company | domain | person_name | title | priority | email | email_status | verify_status | verified_by | verified_on | source_page | linkedin_url | needs_review | note`

| Column | Values / meaning |
|---|---|
| `email_status` | `found` (seen on the site), `guessed` (from a proven pattern), `generic`, `manual` (added by hand) |
| `verify_status` | `unverified` (default), `valid`, `risky`, `invalid` |
| `needs_review` | `yes` when the name or title looks doubtful (the name heuristic has false positives) |

### 8.4 Credits and accounts

- Default mode is about 1 credit per page, so about 4 per company. `--ai` costs more per page. **Check Firecrawl's current free-tier size and pricing on its pricing page before you start**, because these change.
- Each teammate uses **their own** free account and their **own slice** of companies (section 9).
- The script stops at `--budget` and resumes later.

---

## 9. Working as a team (no merge chaos)

Because each person has their own Firecrawl account and Excel locks open files on Windows, do **not** all write to one workbook.

1. **Split**: one person runs Steps A and B and produces the cleaned `Companies` list. Split it into slices by row range (for example rows 1 to 60, 61 to 120) and give each teammate a slice, saved as `sponsors_<name>.xlsx`.
2. Each teammate runs Step C and Step D on their slice only, in their own file.
3. **Close the workbook in Excel before every script run.** If the script cannot write because the file is open, it must stop with a clear message and not lose data. Scripts should write to a temporary file and then rename it, and keep a `.bak` copy before each run.
4. **Merge** (Step F): `python merge_sponsors.py sponsors_a.xlsx sponsors_b.xlsx ... --out sponsors.xlsx`. It combines tabs, deduplicates `Companies` by domain (adding up distinct sources) and `Contacts` by email, or by domain plus lowercase name when there is no email. It never overwrites a verified status with `unverified`.
5. After the merge, only the master `sponsors.xlsx` is edited. Share it through the college Drive or a private team channel. **Do not email workbooks around, and do not upload them to a public place.**

---

## 10. Step D: Manual LinkedIn (teammates, in parallel)

For every row flagged `nothing found`, plus every company with `times_seen >= 2`:

1. Search for: `[company] campus recruiter`, `[company] university relations`, `[company] community manager`, `[company] developer relations`, `[company] marketing manager`, `[company] partnerships`.
2. Prefer people in India, ideally Pune.
3. Add a row in `Contacts`: name, title, `linkedin_url`, `email_status = manual`.
4. Get the email from Hunter or Apollo, or from the company's pattern in `Contacts`.

**No automated LinkedIn scraping, bots or extensions that crawl profiles.**

---

## 11. Step E: Verify emails

1. Filter `Contacts` for `verify_status = unverified` and an email present.
2. Optional free pre-check: drop domains with no mail server (a DNS MX lookup), since there is no point verifying those.
3. Verify with Hunter's verifier, Apollo or any free verification tool. Free tiers are small, so verify **tier-1 companies first** and spread the work across teammates' accounts.
4. Set `verify_status`, `verified_by`, `verified_on`.
5. Treat `risky` and "accept-all / catch-all" results as risky. Do not send to them in the first batches.
6. Only `valid` rows move to Phase 2. Generic inboxes are a last resort.

---

## 12. Phase 2: Outreach (only after Step F)

Start only when the master workbook has 150 to 300 `valid` contacts. Add an `Outreach` tab:
`Tier | Date sent | Replied? | Follow-up date | Outcome | Owner`

### 12.1 Tiers

| Tier | Who | Approach |
|---|---|---|
| 1 | Regular sponsors (`times_seen >= 2`), companies with campus/community programs, Pune companies | Personalised email mentioning their past sponsorship or program, plus an optional LinkedIn note |
| 2 | Good-fit companies with a named, valid contact | Short template with name and company filled in |
| 3 | Generic inboxes, weak fit | Last, or skip |

### 12.2 Sending rules

- Send from the college or **ACM** email, not a personal address.
- A few dozen per day, never hundreds at once. Start with the safest tier-1 `valid` addresses.
- Keep it short: who we are (ACM AISSMS IOIT), what the event is (date, expected participants), what we are asking for (sponsorship, prizes, credits, swag, mentors), what they get (branding, talent access, a workshop slot), and one clear call to action.
- Include an opt-out line (for example "reply STOP and we won't email again") and honour it immediately.
- Watch bounces. If several bounce in one batch, stop, find out why, and re-verify before sending more.
- Follow up **once**, after about a week. Log every send and reply the same day.

---

## 13. Failure handling and troubleshooting

| Problem | What should happen / fix |
|---|---|
| `Set FIRECRAWL_API_KEY in your .env file` | `.env` is missing, in the wrong folder, or the key name is wrong |
| `ModuleNotFoundError` | Activate the venv and run `pip install -r requirements.txt` |
| Playwright can't launch | Run `playwright install chromium` again |
| Workbook can't be saved (`PermissionError`) | Close it in Excel and re-run. The script keeps your data and a `.bak` |
| A platform shows `needs rule` or 0 events in the discovery report | Add or fix that platform's rule (listing path and event URL pattern), or switch it to manual-only and remove it from `platforms.txt` |
| A page returns 0 sponsors | Script falls through the tiers; if all fail it logs to `blocked_urls.txt`. Check it by hand |
| `skipped-robots` | Respect it. Collect that site's sponsors manually if you want them |
| Site blocks you (403, challenge page) | Do **not** hammer it. Fall back (Firecrawl if allowed), or log it as blocked |
| Firecrawl rate limit or out of credits | Raise `--delay`, lower `--limit`, drop `--ai`, or let a teammate with a fresh account run the next slice |
| Same company appears twice | Deduplication is by registered domain. If still doubled, merge rows by hand and note the reason in `Rejected` |
| Deleted junk keeps coming back | The domain wasn't moved to `Rejected`. Add it there |
| `times_seen` looks too high | It should count distinct normalised URLs. Check `Sources` for duplicate URLs |
| Wrong names in `Contacts` | Heuristic false positives. Set `needs_review`, then fix or delete |
| Many bounces later | Verification was skipped or sloppy, or too many were sent at once. Stop and re-verify |

---

## 14. Rules to stay out of trouble

- Respect `robots.txt` and each site's terms in **every** tier, including Playwright and Firecrawl.
- Use delays and one request at a time per site. Never try to defeat an anti-bot wall.
- No automated LinkedIn scraping.
- Collect only publicly available **business** contact details, use them only for this ACM outreach, share the workbook only inside the team, and **delete all personal data after the event**.
- Never commit `.env` or any `.xlsx` file to GitHub. Keep API keys private.
- Keep emails honest and relevant, identify ACM AISSMS IOIT clearly, and always offer an opt-out.

---

## 15. What changed from v1

| Risk in v1 | Fix in v2 |
|---|---|
| Playwright vs Firecrawl contradiction | One rule: requests, then Playwright, then Firecrawl only for Playwright failures, then manual; Firecrawl has its own credit cap |
| robots.txt only checked for static scraping | Checked in every tier; a "no" stops all tiers |
| Platform terms never checked | Step 0 platform check with a decision per platform |
| `auto_discover.py` was vague and risky | Starts from main platform URLs only and walks listing, event and sponsor pages; per-platform rules; no search-engine scraping; honest `needs rule` status instead of guessing |
| Needed hand-fed seed URLs | Removed. The only input is `platforms.txt` with main site URLs |
| `times_seen` inflated by re-runs | Counts distinct normalised hackathon URLs; `Sources` tab prevents repeats |
| Deleted junk reappeared | `Rejected` tab; deleted domains are never added again |
| Several workbooks and Excel file locks | Per-person files, atomic writes, `.bak`, close-Excel rule, `merge_sponsors.py` |
| No verification tracking | `verify_status`, `verified_by`, `verified_on` columns |
| Guessed emails without evidence | Guess only from a proven pattern at that domain |
| No pilot | Step 0 pilot run before scaling |
| Workbooks could leak | `.gitignore` for `*.xlsx` and `.env`, private sharing, delete after the event |
| IEEE/ACM mix-up, numbering gaps, key marked optional | ACM everywhere, numbering fixed, Firecrawl key required for Step C |
| `USER_AGENT` set in only one script | Required in every script that fetches pages |

---

## 16. Phase 1 checklist

- [ ] Python 3.10+, `requirements.txt` installed, `playwright install chromium` done
- [ ] `.env` with `FIRECRAWL_API_KEY`; `.gitignore` includes `.env` and `*.xlsx`
- [ ] ACM contact email in `USER_AGENT` in every script
- [ ] Platform check table filled (use / manual only / skip)
- [ ] Pilot run passed (3 hackathon pages, 3 companies)
- [ ] `platforms.txt` filled with approved platforms only; `auto_discover.py` run and the discovery report checked
- [ ] `sponsor_scraper.py` run; `blocked_urls.txt` checked by hand
- [ ] Human pass done: `decision` set, junk moved to `Rejected`, `category` filled
- [ ] Companies split into slices; each teammate ran `firecrawl_contacts.py` on their slice
- [ ] "nothing found" and `times_seen >= 2` companies covered by manual LinkedIn
- [ ] Emails verified; only `valid` kept for Phase 2
- [ ] Files merged into master `sponsors.xlsx`; list reviewed and frozen
- [ ] *(Later, Phase 2)* tier leads, draft templates, send in small batches, follow up once
