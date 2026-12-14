# ACM Hackathon Sponsor Scraper

Automated pipeline and live local dashboard for building a verified Excel workbook (`sponsors.xlsx`) of **past and recurring hackathon sponsors** and **named contacts** (campus hiring, university relations, developer relations, community, marketing, partnerships) for the **ACM AISSMS IOIT Hackathon**.

> **Scope:** Phase 1 builds, cleans, and verifies the sponsor/contact list. **Phase 2 (outreach) starts only after the list is verified.**

---

## 1. How It Works (Architecture)

```text
platforms.txt (main domains: devfolio.co, unstop.com, mlh.io, ...)
      │
      ▼
[Step A] auto_discover.py      ──► discovered_urls.txt + discovery_report.txt
      │
      ▼
[Step B] sponsor_scraper.py    ──► sponsors.xlsx [Companies, Sources, Rejected, Log]
      │                             (4-tier fallback; deduplicates by registered domain)
      ▼   (human review in Excel: set decision = keep / delete, then --clean)
[Step C] firecrawl_contacts.py ──► sponsors.xlsx [Contacts]
      │                             (free mode via requests+Playwright, or Firecrawl API)
      ├──► rows with "nothing found" ──► [Step D] Manual LinkedIn search (teammates)
      │
      ▼
[Step E] Email verification (Hunter / Apollo / free verifier) ──► valid / risky / invalid
      │
      ▼
[Step F] merge_sponsors.py     ──► merges teammates' sponsors_<name>.xlsx -> master sponsors.xlsx
```

### 4-Tier Scraping Strategy (Credit-Saving)
Every URL in Step B goes through the following tiers in order:

| Tier | Method | Cost | Behavior |
|---|---|---|---|
| **0** | `robots.txt` check (`can_fetch`) | Free | Always checked first. If disallowed, logs `skipped-robots` in `Sources` and stops all tiers for that URL. |
| **1** | `requests` + `BeautifulSoup` | Free | Tried first on every allowed URL. Fast for static HTML pages. |
| **2** | Playwright (headless Chromium) | Free | Runs **only** if Tier 1 fails or returns 0 sponsor links (handles JS-rendered SPAs like Unstop and Devfolio). |
| **3** | Firecrawl API | Credits | Runs **only** if Tier 2 also failed, `FIRECRAWL_API_KEY` is set, and `--fallback-budget` has credits left. |
| **4** | `blocked_urls.txt` | Free | Logs any URL that defeated Tiers 1–3 for manual inspection. |

---

## 2. Repository Files

| File | Purpose |
|---|---|
| `web_ui.py` | Local HTTP server (`127.0.0.1:8765`) for the live dashboard and safe subprocess runner |
| `static/index.html` | Live HTML frontend showing counts, streaming logs, top companies, and extracted emails/contacts |
| `auto_discover.py` | Step A: Discovers hackathon event URLs from main domains in `platforms.txt` |
| `sponsor_scraper.py` | Step B: Scrapes sponsor sections into `sponsors.xlsx` (`--clean` moves `delete` rows to `Rejected`) |
| `firecrawl_contacts.py` | Step C: Finds named staff and emails on company websites (`--free` mode or Firecrawl API) |
| `merge_sponsors.py` | Step F: Combines teammates' `sponsors_<name>.xlsx` workbooks into master `sponsors.xlsx` |
| `scraper_common.py` | Shared URL normalization, registered-domain extraction, `robots.txt` cache, HTML fetchers, atomic Excel I/O |
| `platforms.txt` | Main hackathon platform domains to discover from |
| `skip_domains.txt` | Domains that are never sponsors (socials, platforms, tools, own college) |
| `.env.example` | Template for `.env` (`FIRECRAWL_API_KEY` and `ACM_USER_AGENT`) |
| `requirements.txt` | Python dependencies |

---

## 3. Setup

### 3.1 Install Python & Dependencies
Python 3.10+ is required. Using `uv` (recommended) or standard `venv`:

```powershell
# Using uv
uv venv venv
uv pip install --python venv\Scripts\python.exe -r requirements.txt
venv\Scripts\playwright install chromium
```

```powershell
# Or using standard venv
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
playwright install chromium
```

### 3.2 Configure `.env`
Copy `.env.example` to `.env` (already gitignored) and fill in your values:

```env
FIRECRAWL_API_KEY=fc-your-key-here
ACM_USER_AGENT=ACM-AISSMS-IOIT-SponsorResearch/1.0 (contact: your-acm-email@example.com)
```

- `FIRECRAWL_API_KEY` is required for Firecrawl contact scraping (Step C) and Tier-3 fallback. You can still run Step A, Step B, and Step C (`--free`) with **0 credits**.
- `ACM_USER_AGENT` identifies your team politely to site owners.

---

## 4. Running via Live HTML Dashboard (Recommended)

Start the local dashboard server:

```powershell
venv\Scripts\python.exe web_ui.py
```

Open **`http://127.0.0.1:8765`** in your browser. From the UI you can:
1. Set your workbook filename (e.g. `sponsors.xlsx` or `sponsors_yourname.xlsx`), platform limit, and Firecrawl budget.
2. Click **1. Auto-Discover** (`auto_discover.py`).
3. Click **2. Scrape Sponsors** (`sponsor_scraper.py`).
4. Review `sponsors.xlsx` in Excel (mark junk rows `decision = delete`), close Excel, and click **Clean Deleted**.
5. Click **3. Find Contacts (Free)** for 0-credit extraction, or **Find Contacts (Firecrawl)** when `.env` has your key.
6. Watch live logs, counts, top companies (`times_seen`), and extracted contacts/emails update in real time.

---

## 5. Running via CLI

### Step A: Auto-Discover Hackathon URLs
```powershell
venv\Scripts\python.exe auto_discover.py --platforms platforms.txt --limit-per-platform 40 --since 2023 --out discovered_urls.txt
```
- Outputs `discovered_urls.txt` (normalized, deduplicated) and `discovery_report.txt` (`ok`, `needs rule`, `blocked`, `skipped-robots`).
- Skips URLs already recorded in the `Sources` tab of `sponsors.xlsx`.

### Step B: Scrape Sponsors into Excel
```powershell
venv\Scripts\python.exe sponsor_scraper.py --urls discovered_urls.txt --out sponsors.xlsx --fallback-budget 30
```
- Also reads `hackathon_urls.txt` if present for any extra manual URLs.
- Deduplicates companies by registered domain (`www.acme.com` and `careers.acme.com` merge).
- `times_seen` counts **distinct normalized hackathon URLs** — repeat/regular sponsors naturally rise to the top.
- `region_fit` tags each row (`india`, `global-tech`, or `foreign-local`) for your later review without discarding broad results.

**Human Review Pass (Required before Step C):**
1. Open `sponsors.xlsx` -> `Companies` tab.
2. Set `decision` to `keep` for good-fit companies, or `delete` for non-companies / bad fits.
3. Save and **close Excel**, then run:
   ```powershell
   venv\Scripts\python.exe sponsor_scraper.py --out sponsors.xlsx --clean
   ```
   This moves `delete` domains to the `Rejected` tab so they never reappear on future runs.

### Step C: Find Contacts & Emails
**Free mode (0 Firecrawl credits, `requests` + Playwright):**
```powershell
venv\Scripts\python.exe firecrawl_contacts.py --in sponsors.xlsx --free --auto-keep --limit 20
```

**Firecrawl mode (uses `FIRECRAWL_API_KEY` from `.env`, targets `decision = keep` rows):**
```powershell
venv\Scripts\python.exe firecrawl_contacts.py --in sponsors.xlsx --limit 40 --budget 900
# Optional: --ai for higher accuracy on top-tier companies (+4 credits/page)
```
- Respects each company's `robots.txt`.
- Extracts `mailto:` links, domain emails (`found`), named staff (`primary` for campus/HR/devrel/community/marketing/partnerships, `secondary` for founder/CEO), and guesses emails (`guessed`) **only** when a real personal email on that domain proves the pattern.
- Saves after every company so runs can be stopped and resumed safely.

### Step D & E: Manual LinkedIn + Email Verification
- **Manual LinkedIn (No bots/scrapers):** Split companies flagged `nothing found: do manual LinkedIn search` across teammates. Search `[company] campus recruiter`, `university relations`, `developer relations`, `community manager`, `marketing manager`, and record name, title, and `linkedin_url` in `Contacts`.
- **Verify Emails:** Run `guessed` and unverified `found` emails through Hunter, Apollo, or a free email verifier and set `verify_status` (`valid`, `risky`, `invalid`).

### Step F: Merge Teammate Workbooks
Each teammate can work on their own slice (`sponsors_alice.xlsx`, `sponsors_bob.xlsx`), then merge into master `sponsors.xlsx`:
```powershell
venv\Scripts\python.exe merge_sponsors.py sponsors_alice.xlsx sponsors_bob.xlsx --out sponsors.xlsx
```
- Deduplicates `Companies` by domain and `Contacts` by email (or `(domain, lowercase name)`).
- Never overwrites a `valid` verification status with `unverified`.

---

## 6. Workbook Schema (`sponsors.xlsx`)

- **`Companies`**: `company | website | domain | times_seen | first_seen | last_seen | confidence | region_fit | platforms | sources | category | decision`
- **`Contacts`**: `company | domain | person_name | title | priority | email | email_status | verify_status | verified_by | verified_on | source_page | linkedin_url | needs_review | note`
- **`Sources`**: `url | platform | tier_used | status | companies_found | date`
- **`Rejected`**: `domain | reason | date`
- **`Log`**: `script | started | finished | urls_ok | urls_failed | credits_used | notes`

---

## 7. Rules & Data Hygiene

- **Respect `robots.txt` and site terms** across every tier (`requests`, Playwright, and Firecrawl).
- **No automated LinkedIn scraping.**
- **Atomic writes:** Every workbook save creates a `.bak` backup and writes via a temporary file. Always close Excel before running scripts.
- **Privacy:** `.gitignore` excludes `.env`, `*.xlsx`, `*.bak`, and runtime URL logs. Never commit contact workbooks or API keys to GitHub, and delete collected personal contact data after the event.
