# Internship Engine

A free, serverless pipeline that finds remote paid internships every morning, filters out the ones that don't fit, scores the rest with an LLM, and prepares a tailored one-page resume for the best matches. I review each one and press submit myself.

Built with Google Apps Script, Google Sheets, Gmail and the Gemini API free tier. Running cost: ₹0.

> **Status: paused on 31 December 2026.** It ran on a daily schedule from 22 to 31 December 2026. The scheduling and scoring worked, but no role was shortlisted. The main cause was a bug in how I read LinkedIn alert emails, plus feeds that had no internships. Details and lessons are under [Results](#results-and-what-i-learned).

![System map](system-map.png)

*The full design (v0.1.4). What actually ran in production is listed under [Results](#results-and-what-i-learned).*

---

## Why I built it

Applying to internships by hand meant checking five or six sites every day, reading postings that turned out to be unpaid or office-only, and rewriting my resume each time. I wanted the boring parts automated, with four hard limits:

- **Free.** No paid APIs, servers or scrapers.
- **Allowed.** No logging in to job sites as me, no scraping LinkedIn, no automated submitting.
- **Truthful.** The tailored resume can only use facts I've written down and verified.
- **Human in the loop.** The system prepares; I decide and submit.

## How it works

Every day, on Google's servers:

| Time | Step | What happens |
|---|---|---|
| 05:30 | `watchPrograms` | Checks government internship pages (PM Internship, Digital India and others) and flags changes. *Built in v0.1.4, not deployed.* |
| 06:00 | `fetchFeeds` | Pulls new roles from public job feeds: Greenhouse, Lever and Ashby company boards, Remote OK, We Work Remotely. |
| 06:20 | `parseAlerts` | Reads job-alert emails in Gmail (LinkedIn, Internshala, Wellfound, Unstop); each job link becomes a row. |
| 06:40 | `filterJobs` | Plain code rules drop roles that are not remote, not open to India, unpaid, under ₹10,000/month, stale or duplicates. Each drop is archived with its reason. |
| 07:00 | `scoreJobs` | Gemini scores what's left out of 100: learning (30), network (25), fit (20), pay (15), novelty (10), with a confidence level. |
| 07:30 | `tailorTop` | For the top 3, checks the posting is still open, then Gemini **chooses** bullets from my career bank by index; the script builds a one-page PDF from a Google Docs template and drafts a short note. |
| 07:45 | `checkReplies` | Looks for emails from companies I applied to. |
| 08:00 | `sendDigest` | One email with the picks, scores, reasons, PDF links and government updates. |
| 18:00 | `eveningRun` | Reads fresh alerts only; sends a fast-lane email if a role scores 80 or more. |

Everything lives in one Google Sheet:

| Tab | Holds |
|---|---|
| Jobs | Every role that passed the rules, with score, status, PDF link and note |
| Archive | Roles that were dropped, and the rule that dropped them |
| Programs | Government and fellowship programs being watched |
| Companies | Company job boards to pull from (Greenhouse, Lever, Ashby) |
| AnswerBank | Standard answers for application forms |
| Settings | Thresholds and switches (minimum pay, score cut-off, top N, pause) |
| Log | One row per run: function, items in, items out, errors, seconds |

## Design decisions

**Rules before AI.** Cheap, predictable code runs first, so Gemini only sees roles that could really work. This keeps the run inside the free tier and makes most rejections explainable ("dropped: unpaid").

**The AI chooses, it doesn't write.** For the resume, Gemini returns index numbers like `{"exp": [2, 0, 3, 1]}`. The script copies the matching text from `career-bank.json`. The model can't invent a skill or a number because it never writes resume text. The short note is the one AI-written field, and I read it before using it.

**Two-key de-duplication.** The same job arrives from different sources with different links, so each row has `job_id` (a hash of the cleaned URL) and `dedupe_key` (company + title, lower-cased, noise words removed).

**Built for Apps Script's limits.** Every run must finish in 6 minutes, and daily trigger time is capped. Feeds are fetched in parallel with `UrlFetchApp.fetchAll`, Gemini gets 10 roles per call, and long jobs stop early and continue on the next run. `LockService` stops two scheduled runs writing to the sheet at once.

**Secrets stay out of code.** The Gemini key is stored in Script Properties, never in the code, the sheet or this repo.

**No auto-submit.** Most job sites ban automated applying, mass applications convert badly at intern level, and a human check catches wrong facts. The engine stops at "ready for review".

## Results and what I learned

| Metric | Value |
|---|---|
| Days it ran on schedule | 10 (22 to 31 December 2026) |
| Roles checked from open feeds (Remote OK, We Work Remotely) | about 2,200, roughly 200 a day |
| Feed roles that were remote internships | 0 |
| Roles read from LinkedIn job-alert emails | 52 |
| Dropped by rules (Archive) | 4 |
| Scored by Gemini and skipped as weak | 39 |
| Shortlisted (score 55 or more) | 0 |
| Tailored resumes generated automatically | 0 |

*Numbers come from the Log, Jobs and Archive tabs. The full sheet export is in [Internship Engine (1).pdf](<Internship Engine  (1).pdf>); IDs and my email are blanked out.*

**What ran in production:** the 8 daily jobs from v0.1.3 (collect, filter, score, tailor, replies, digest, evening run). The company-boards list was left empty, so the Greenhouse, Lever and Ashby feeds never ran, and the government page watcher (v0.1.4) was never installed.

**What worked:** the schedule ran unattended every day, the rules archived roles with a reason, Gemini scored roles in batches, the digest arrived every morning, and every run was logged with its time and errors.

**What went wrong:**

1. **The LinkedIn email reader saved HTML code instead of job details.** It found each job link, then cut the email's HTML at a fixed number of characters after the link and tried to read the company and title from that piece. The cut often landed in the middle of an image tag, so the company came out as text like `<img class="inline-block ...` and titles were mixed with style names. The rules and Gemini then judged that garbage, so every role scored low. One "Project Manager Intern" was even archived as a senior role.
2. **The open feeds had no internships.** Remote OK and We Work Remotely list about 200 new roles a day, but they're almost all full-time and senior, so none passed the intern filter.
3. **Alert emails come in many formats.** Several were "alert created", interview-invite or update emails, not job lists. The engine logged "0 roles read" for each, which helped me spot them.
4. **Setup bugs.** Pop-ups in code that runs unattended hung until Google stopped them at 6 minutes, and a Drive permission left unticked on the consent screen broke file access. I fixed both: notices instead of pop-ups, and an `authorize()` function that requests every permission at once.

**The lesson:** I tested the parsers on emails I had imagined, not on real ones. A single saved LinkedIn alert run through the parser would have shown the bug on day one.

**What I'd do differently:**

- Save one real email per platform as a test file, strip all HTML tags first, and only then look for the title and company.
- Add a check that flags any row whose company or title contains `<` or `class=`, so bad parsing is caught before scoring.
- Start from where Indian interns are actually hired (Internshala, LinkedIn India, Wellfound, Indian startups' career pages) and fill the company-boards list before switching on the feeds.
- Score 20 roles by hand first, and use them as a fixed test set to tune the prompt and the cut-off.
- Add a filling helper (a Chrome extension) that fills application forms but never submits.

## Run it yourself

1. Create a Google Sheet, open **Extensions → Apps Script**, and paste `Engine.gs`.
2. Copy `career-bank.example.json`, fill it with your own true facts, and upload it to Google Drive.
3. Reload the sheet and use the **Engine** menu: Setup → Set Gemini API key → Test feeds and settings → Install daily schedule.
4. Get a free Gemini API key from Google AI Studio. Note that on the free tier Google may use prompts to improve its products, so only put resume-level facts in your career bank.
5. Pause any time with **Engine → Pause / resume**.

## Files

| File | What it is |
|---|---|
| `Engine.gs` | The whole engine (Apps Script, about 850 lines) |
| `career-bank.example.json` | Shape of the career bank, with made-up content |
| `Internship Engine (1).pdf` | Export of the live sheet: Jobs, Archive, Programs, Log |
| `system-map.png` | Full system map |
| `architecture.png` | Simple architecture diagram |

## Tech

Google Apps Script · Google Sheets · Gmail · Google Drive and Docs (PDF export) · Gemini API (JSON output) · public ATS feeds (Greenhouse, Lever, Ashby) · RSS
