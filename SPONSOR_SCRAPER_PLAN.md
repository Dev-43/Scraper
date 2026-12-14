# Sponsor Lead Collection Plan: ACM Hackathon

Goal: automatically build an Excel workbook (`sponsors.xlsx`) of **regular and past hackathon sponsors** and **named people** (not generic inboxes) with verified emails. **Phase 1 is strictly building and verifying the list; Phase 2 (outreach) happens only after the list is ready.**

---

## 1. Decisions we made

| Topic | Decision |
|---|---|
| Priority | **List first, outreach later.** Do not draft or send emails until `sponsors.xlsx` is built and verified. |
| Who to contact | Named staff who reply: campus hiring, university relations, talent acquisition, HR, developer relations, community, marketing, partnerships. Founders/CEOs only for small companies. |
| Language & Output | Python, appending & deduplicating directly into **`sponsors.xlsx`** (tabs: `Companies`, `Contacts`). |
| Source discovery | **Automated search** across Devpost, Devfolio, Unstop, MLH, HackerEarth/HackerRank, Hack2skill, DoraHacks, ETHGlobal, and Indian/Pune college fests (plus optional `hackathon_urls.txt`) |
| Regular sponsors | Tracked automatically via `times_seen` — companies appearing across multiple past hackathons rise to the top. |
| JS rendering & scraping | **3-tier fallback:** (1) `requests` first (0 credits) -> (2) **Playwright** only if static scrape returns empty/JS-only (0 credits) -> (3) log any still-blocked sites to `blocked_urls.txt`. **Save Firecrawl credits** for company contact/people scraping. |
| LinkedIn | **Manual only**, split across teammates. No automated scraping (terms violation, accounts get banned). |
| Email lookup & verify | Pattern guessing in the script, then verify with Hunter / Apollo / a free verifier. |
| Volume target | 150 to 300 well-matched contacts, not thousands. Quality beats quantity. |

---

## 2. Pipeline overview

### Phase 1: Build the List (Now)

```
[Step A] auto_discover.py      -> searches Devpost, Devfolio, Unstop, MLH, HackerEarth/HackerRank
                                  for past & recurring hackathons -> feeds URLs to Step B
      |
      v
[Step B] sponsor_scraper.py    -> scrapes sponsor sections (free requests + Firecrawl for JS sites)
                                  -> appends & deduplicates into sponsors.xlsx [Companies tab]
      |
      v   (quick human pass in Excel: delete junk rows)
[Step C] firecrawl_contacts.py -> scrapes company /team /about /careers pages
                                  -> appends people & guessed/found emails into sponsors.xlsx [Contacts tab]
      |
      +--> rows flagged "nothing found" --> [Step D] manual LinkedIn search (teammates)
      |
      v
[Step E] verify emails (Hunter / Apollo / free verifier) -> mark valid / risky / invalid
```

### Phase 2: Outreach (Later — after Phase 1 is done)

```
[Step F] Tier leads in sponsors.xlsx -> send small daily batches from college/ACM email -> track & follow up once
```

---

## 3. Files

| File | Purpose |
|---|---|
| `auto_discover.py` | Searches Unstop, Devfolio, Devpost, MLH, HackerEarth/HackerRank for past hackathon pages |
| `sponsor_scraper.py` | Scrapes discovered URLs (and optional `hackathon_urls.txt`), appends sponsors to `sponsors.xlsx` |
| `firecrawl_contacts.py` | Reads `Companies` tab in `sponsors.xlsx`, finds people/emails, appends to `Contacts` tab |
| `requirements.txt` | Python dependencies (`requests`, `beautifulsoup4`, `openpyxl`, `playwright`, `firecrawl-py`, `python-dotenv`) |
| `sponsors.xlsx` | **Generated output** (Excel workbook with `Companies` and `Contacts` sheets) |
| `.env` | **You create this**: holds `FIRECRAWL_API_KEY` |
| `hackathon_urls.txt` | **Optional**: add any specific URLs you want included alongside auto-discovery |

---

## 4. One-time setup

1. Install Python 3.10 or newer.
2. Put all files in one folder and open a terminal there.
3. (Recommended) create a virtual environment:
   ```
   python -m venv venv
   venv\Scripts\activate        # Windows
   source venv/bin/activate     # Mac/Linux
   ```
4. Install dependencies and Playwright's Chromium browser:
   ```
   pip install -r requirements.txt
   playwright install chromium
   ```
5. (Optional, only if using Firecrawl fallback/`--ai`) Create a free Firecrawl account and add `FIRECRAWL_API_KEY=fc-xxxxxxxxxxxxxxxx` to `.env`.
7. Open `sponsor_scraper.py` and replace `YOUR_EMAIL_HERE` in `USER_AGENT` with a real team email, so site owners can contact us if our requests bother them.
8. Never commit `.env` to GitHub. Add it to `.gitignore`.

---

## 5. Phase 1 — Step A & B: Auto-discover hackathons & collect sponsors into Excel

### 5.1 Prominent platforms for finding hackathon sponsors

- **Devpost** (`devpost.com`) & **MLH** (`mlh.io`): Large global & student hackathon directories with public sponsor sections.
- **Devfolio** (`devfolio.co`): Dominant in Indian college & Web3 hackathons; nearly every event page has a Sponsors/Partners section.
- **Unstop** (`unstop.com`): Largest Indian college competition/hackathon platform; lists corporate sponsors and hiring partners.
- **Hack2skill** (`hack2skill.com`): Very active in Indian college & corporate-partnered hackathons.
- **HackerEarth** (`hackerearth.com`) & **HackerRank** (`hackerrank.com`): Corporate & campus hiring hackathons.
- **DoraHacks** (`dorahacks.io`) & **ETHGlobal** (`ethglobal.com`): Developer/Web3/AI hackathons with clear sponsor & bounty rosters.
- **TechGig** (`techgig.com`) & **Indian/Pune College Fest Sites** (e.g., IIT Techfests, COEP MindSpark, PICT, VIT): Standalone `/sponsors` pages of past college fests.

### 5.2 Three-tier scraping (save Firecrawl credits)

1. **Tier 1 — `requests` + `BeautifulSoup` (0 credits):** Tried first on every URL. Fast and free for static sites (Devpost, MLH, simple college fest pages).
2. **Tier 2 — Playwright headless Chromium (0 credits):** Run **only** on URLs where Tier 1 fails or returns 0 sponsor links (JS-rendered SPAs like Devfolio, Unstop, Hack2skill, DoraHacks, HackerEarth).
3. **Tier 3 — Log unscrapable sites (`blocked_urls.txt`):** If both `requests` and Playwright are blocked (e.g., strict Cloudflare/anti-bot wall) or return nothing, log the URL to `blocked_urls.txt` and move on. You can inspect those few manually or optionally pass `blocked_urls.txt` to Firecrawl—**saving your Firecrawl credits for Step C (finding named contacts on company websites).**

### 5.2 Run it

```
python auto_discover.py --platforms devpost,devfolio,unstop,mlh,hackerearth --limit 40 --out discovered_urls.txt
python sponsor_scraper.py --urls discovered_urls.txt --out sponsors.xlsx
```

Options for `sponsor_scraper.py`:

| Option | Default | Meaning |
|---|---|---|
| `--urls` | `discovered_urls.txt` | Input URL file (also reads `hackathon_urls.txt` if present) |
| `--out` | `sponsors.xlsx` | Excel workbook (`Companies` tab; appends & deduplicates by domain) |
| `--delay` | `2.0` | Seconds between requests (keep polite) |
| `--use-firecrawl` | `auto` | Falls back to Firecrawl when a page is JS-rendered (e.g. Unstop, Devfolio, HackerRank) |

### 5.3 What it does

- Checks `robots.txt` for static scrapes and skips disallowed pages.
- Finds external company links, ignoring social media and platforms (LinkedIn, GitHub, Devpost, Unstop, Devfolio, HackerRank, etc.).
- Prefers links inside "Sponsors" / "Partners" sections (`confidence = high`).
- **Appends to `sponsors.xlsx` (`Companies` tab)** and merges duplicates by domain.
- Increments `times_seen` across runs — **companies with `times_seen >= 2` are regular hackathon sponsors** and your highest-priority targets.

### 5.4 `Companies` tab columns (`sponsors.xlsx`)

`company | website | domain | times_seen | confidence | platforms | sources`

### 5.5 Quick Excel review (do not skip)

Open `sponsors.xlsx` (`Companies` tab) and:
- Delete rows that are not companies (tools, news sites, college sites, random links).
- Delete companies that are clearly a bad fit (no connection to students, freshers, or tech).
- Sort by `times_seen` descending so regular sponsors are at the top.

---

## 6. Phase 1 — Step C: Find people and emails with Firecrawl

### 6.1 Run it

Start small to test:
```
python firecrawl_contacts.py --in sponsors.xlsx --limit 3
```

Then the real run:
```
python firecrawl_contacts.py --in sponsors.xlsx --limit 40 --budget 900
```

Options:

| Option | Default | Meaning |
|---|---|---|
| `--in` | `sponsors.xlsx` | Excel workbook (reads `Companies` tab, appends to `Contacts` tab) |
| `--limit` | `40` | Max companies per run |
| `--budget` | `900` | Stop when this many credits are used |
| `--paths` | `/team /about /contact /careers` | Pages tried on each site |
| `--ai` | off | Use Firecrawl AI extraction (more accurate, +4 credits per page) |
| `--delay` | `1.0` | Seconds between requests |

### 6.2 What it does, per company

1. Scrapes each path (e.g. `https://company.com/team`) with Firecrawl as text.
2. **Finds people**: a line with a relevant job title next to a line that looks like a name.
3. **Finds emails**: only addresses on the company's own domain.
4. **Guesses emails**: if it sees `firstname.lastname@company.com`, it applies that pattern to other people found (`email_status = guessed`).
5. **Appends rows** directly to the `Contacts` tab in `sponsors.xlsx` right away, so nothing is lost if it stops.
6. Skips companies already processed in `Contacts` (safe to resume across runs or with a teammate's API key).
7. If nothing is found, writes one row with `note = nothing found: do manual LinkedIn search`.

### 6.3 `Contacts` tab columns (`sponsors.xlsx`)

| Column | Meaning |
|---|---|
| `company`, `domain` | Company name and domain |
| `person_name`, `title` | Person found and their job title |
| `priority` | `primary` (campus/HR/devrel/community/marketing/partnerships) or `secondary` (founder/CEO) |
| `email` | Address, if known or guessed |
| `email_status` | `found` (seen on site), `guessed` (built from pattern, **must verify**), `generic` (info@-type inbox, fallback only) |
| `source_page` | Page the data came from |
| `note` | Flags such as "nothing found" |

### 6.4 Credits (important)

- Firecrawl's free tier has a limited credit pool (check current pricing before starting).
- Auto-discovery + JS-heavy hackathon pages (Unstop/Devfolio/HackerRank) use ~1 credit per page; company contact scraping uses ~4 credits per company (default mode) or ~20 (`--ai` mode).
- If credits run low, teammates can each use their own free Firecrawl account and run slices of `sponsors.xlsx`.

---

## 7. Phase 1 — Step D: Manual LinkedIn (teammates, in parallel)

For every company flagged `nothing found`, plus your top-priority regular sponsors (`times_seen >= 2`):

1. Search LinkedIn for: `[company] campus recruiter`, `[company] university relations`, `[company] community manager`, `[company] developer relations`, `[company] marketing manager`.
2. Prefer people based in India (ideally Pune).
3. Add name, title, and profile link to the `Contacts` tab in `sponsors.xlsx`.
4. Find the email via Hunter / Apollo or the company's email pattern (visible in `Contacts` for that domain).

Do **not** use automated LinkedIn scrapers or bots.

---

## 8. Phase 1 — Step E: Verify emails

1. Filter `Contacts` for `guessed` and unverified `found` emails.
2. Run them through Hunter's verifier, Apollo, or any free email verification tool.
3. Mark each as `valid`, `risky`, or `invalid`. **Only `valid` addresses move to Phase 2.**
4. Generic inboxes (`info@`, `contact@`) are a last resort.

---

## 9. Phase 2: Outreach (Do this later, after the list is verified)

Once `sponsors.xlsx` has 150–300 verified contacts, add outreach tracking columns to `Contacts` (or a new `Outreach` tab):
`Tier | Date sent | Replied? | Follow-up date | Outcome | Owner`

### 9.1 Tiers

| Tier | Who | Approach |
|---|---|---|
| 1 | Regular hackathon sponsors (`times_seen >= 2`), companies with campus/community programs, Pune companies | Personalized email (mention past sponsorship or program) + optional LinkedIn note |
| 2 | Good-fit companies with a named contact | Short templated email with person's name and company filled in |
| 3 | Generic inboxes, weak fit | Send last, or skip |

### 9.2 Sending rules

- Send from the college or ACM email, not a personal address.
- Send **a few dozen per day**, not hundreds at once.
- Keep it short: who we are (ACM AISSMS IOIT), what the event is (date, expected participants), what we're asking for (sponsorship, prizes, credits, swag, mentors), what they get (branding, talent access, workshop slot), and one clear call to action.
- Include a simple opt-out (e.g. "reply STOP and we won't email again") and follow up **once** after about a week.

---

## 10. Troubleshooting

| Problem | Fix |
|---|---|
| `Set FIRECRAWL_API_KEY in your .env file` | `.env` is missing, in the wrong folder, or the key name is wrong |
| `ModuleNotFoundError` | Run `pip install -r requirements.txt` (with `venv` activated) |
| Unstop / Devfolio / HackerRank returns 0 sponsors | Make sure `--use-firecrawl auto` (or `always`) is enabled; these sites require JS rendering |
| `[skip] robots.txt disallows` | Respect it and skip, or collect manually |
| Firecrawl rate limit / credits running out | Raise `--delay`, lower `--limit`, drop `--ai`, or rotate to a teammate's free Firecrawl key |
| Wrong names in `Contacts` tab | Heuristic false positives — delete during your Excel review pass |

---

## 11. Rules to stay out of trouble

- Respect `robots.txt` and each site's terms. Keep delays between requests.
- No automated LinkedIn scraping.
- Collect only publicly available business contact details, use them only for this outreach, and delete them when the event is over.
- Keep API keys private (`.env` in `.gitignore`).

---

## 12. Phase 1 checklist (current focus)

- [ ] Python 3.10+ and dependencies installed (`requirements.txt`)
- [ ] `.env` created with `FIRECRAWL_API_KEY`
- [ ] Real contact email set in `USER_AGENT`
- [ ] `auto_discover.py` run across Devpost, Devfolio, Unstop, MLH, HackerEarth/HackerRank
- [ ] `sponsor_scraper.py` run, `sponsors.xlsx` (`Companies` tab) reviewed and sorted by `times_seen`
- [ ] `firecrawl_contacts.py` tested (`--limit 3`), then run in slices
- [ ] `Contacts` tab reviewed; "nothing found" companies handed out for manual LinkedIn
- [ ] Emails verified (`valid` / `risky` / `invalid`)
- [ ] *(Later — Phase 2)* Tier leads, draft templates, send in small batches, track replies
