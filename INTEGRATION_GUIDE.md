# Rank Road — Integration Guide
> For the agent integrating this project into the ArivuPro Exam Preparation App

---

## What This Project Is

**Rank Road** is a personalised, day-by-day study roadmap generator for Indian professional exam students — CA (Chartered Accountant), CS (Company Secretary), and CMA (Cost & Management Accountant).

A student opens their course page, enters their exam attempt and study hours, and gets a complete day-wise study plan from today until exam day — with daily tasks, morning recaps, mock exam slots, revision phases, MCQ quizzes, a leaderboard, error log, YouTube revision cards, and offline support.

**This is the base layer of the entire exam prep app.** Everything else — AI evaluation, question paper generation, PYQ practice, mentor sessions — sits on top of the roadmap this project generates.

---

## The 25 Course Pages

Each course is a fully self-contained single HTML file (~500 KB–2.5 MB). No server needed to run them.

| Exam Board | Level | Pages | CFG.id values |
|---|---|---|---|
| CA (ICAI) | Foundation | 1 | `ca-foundation` |
| CA (ICAI) | Intermediate | 3 | `ca-inter-g1`, `ca-inter-g2`, `ca-inter-both` |
| CA (ICAI) | Final | 3 | `ca-final-g1`, `ca-final-g2`, `ca-final-both` |
| CS (ICSI) | CSEET | 1 | `cseet` |
| CS (ICSI) | Executive | 3 | `g1`, `g2`, `both` |
| CS (ICSI) | Professional | 3 | `cspro-g1`, `cspro-g2`, `cspro-both` |
| CMA (ICMAI) | Foundation | 1 | `cma-foundation` |
| CMA (ICMAI) | Intermediate | 3 | `cma-inter-g1`, `cma-inter-g2`, `cma-inter-both` |
| CMA (ICMAI) | Final | 7 | `cma-final-g3`, `cma-final-g4-spmbv/rmbi/ents`, `cma-final-both-spmbv/rmbi/ents` |

> **`CFG.id`** is the unique identifier for every course. Use it as a foreign key when integrating with your database or routing logic.

---

## How a Study Plan Is Created

### The Source Data

Each course's syllabus lives in one of these editable files:

| Course family | Source file |
|---|---|
| CA Inter | `source/inter_data.py` |
| CA Final | `source/CA_Final_Data_Dec2026.xlsx` |
| CA Foundation | `source/CA_Foundation_Data_Dec2026.xlsx` |
| CS Executive | `source/cs_executive_data.xlsx` |
| CS Professional | `source/cs_professional_data.xlsx` |
| CSEET | `source/cseet_data.xlsx` |
| CMA (all levels) | `source/cma_data.xlsx` |

Each file defines: subjects, chapters, units, estimated study hours per unit, chapter priority (High / Medium / Low), exam paper structure, and exam dates.

### The Build Pipeline

```
Syllabus file (Excel / Python)
        ↓
   *_gen.py script         ← generates plan JSON (165–189 day schedules)
        ↓
   plan_*.json              ← one file per course/group
        ↓
   *_build.py script        ← injects plan + questions + YouTube key into template
        ↓
   inter_template.html      ← the single master HTML/JS template
        ↓
   site/[course]/index.html ← the deployed page (fully self-contained)
```

**To rebuild after any syllabus or code change:**
```bash
cd source
python inter_build.py      # CA Inter
python ca_final_build.py   # CA Final
python ca_foundation_build.py
python cs_build.py
python cspro_build.py
python cseet_build.py
python cma_build.py        # All 11 CMA pages
```

### The Plan Algorithm (`ENGINE.buildPlan`)

The plan engine runs entirely in the browser (client-side JavaScript). When a student sets up or changes their plan, the engine runs in real time and produces a day-by-day schedule.

**Inputs the student provides:**
- Exam attempt (e.g., January 2027 / May 2027)
- Study start date
- Daily hours preset (Full-time / Part-time / Working professional) or custom hours per month
- Optional: subject weights, chapter weights, coaching hours, holidays

**What the engine produces:**

It divides the available time into three phases:

| Phase | What happens |
|---|---|
| **Phase 1 — Study (SM + PYQ)** | First complete reading of all chapters, with ICAI/ICSI/ICMAI illustrations and past-year questions |
| **Revision 1** | Faster second pass (~42% of Phase 1 time per chapter) |
| **Revision 2** | Condensed revision (~30% of Phase 1 time), highest-priority chapters first |
| **Finals** | Day-before and inter-paper revision tasks; exam days and rest days |

Inside each phase, the engine:
1. Calculates available study hours per day (after deducting holidays, coaching, recap time)
2. Allocates chapter units proportionally, weighted by subject importance and chapter priority
3. Schedules 3 mock exam cycles at appropriate points in the timeline
4. Adds morning recaps, session recaps, weekly tests, and error log reviews
5. Generates warnings if the schedule is too tight to fit everything

**Output — the `DAYS` array:**

Every day in the plan has this structure:

```javascript
{
  d: "2026-10-05",           // Date
  p: "Phase 1 – Study",      // Phase name
  h: 8.5,                    // Total planned hours
  sess: [                    // Sessions (grouped by subject)
    {
      s: "AA",               // Subject code
      h: 4,
      items: [
        { t: "AA Ch 5 — AS-based numericals [HIGH]", k: "AA-5", h: 2 },
        { t: "Session recap — 15 min: write key formats from memory", h: 0.25 }
      ]
    }
  ],
  keys: ["AA-5", "AA-7"]     // Chapters covered (used for next-day recap)
}
```

---

## Features in the App

### 1. Today's Tasks
The student sees today's sessions, tasks, and hours. Ticking a task saves progress to `localStorage`. Each tick awards XP. If 80%+ of tasks are done, the streak counter increments.

### 2. Calendar View
A 3-month grid. Each day is colour-coded: study day, mock day, exam day, holiday. Hovering shows the phase and task count.

### 3. Chapters & Progress
A table of all chapters grouped by subject. Shows Phase 1 / Revision 1 / Revision 2 completion as progress bars. Students can rate each chapter (1–5 stars) — low-rated chapters surface automatically in the Error Log on revision days.

### 4. Roadmap View
A visual journey path showing all phases and milestones as connected nodes. Nodes animate as the student progresses through phases.

### 5. My Plan (Wizard)
The plan setup and editor. Three tabs:
- **Setup:** Attempt, start date, hours preset
- **Details:** Subject weights, chapter weights, coaching schedule, holidays
- **Analysis:** Hours breakdown, mock dates, feasibility warnings

Changing any setting regenerates the plan instantly in the browser.

### 6. MCQ Quiz
Inline quiz cards powered by the question bank. A bottom sheet shows 8 questions per session, with 4 options each, shuffled order, and immediate right/wrong feedback. Questions are matched to the chapters the student is studying that day.

**Question bank scale:**

| Course family | Keys (chapter-units) | Questions |
|---|---|---|
| CA Foundation | 112 | 672 |
| CA Inter | 122 | 732 |
| CA Final | 201 | 1,086 |
| CS Executive + CSEET + CS Pro | 76 | 456 |
| CMA Foundation | 103 | 618 |
| CMA Inter | 355 | 2,130 |
| **Total** | **969** | **~5,694** |

### 7. Mock & Weekly Test Tracker
Students log their mock exam and weekly test scores. The app shows verdicts (target met / below target), score trends across 3 mock cycles, and links weak scores to the Error Log.

### 8. Error Log
Students log mistakes made in tests or during study. The log:
- Groups errors by subject and chapter
- Surfaces them automatically on revision days
- Flags chapters rated ≤2 stars
- Shows a summary of the most-broken topics

### 9. Leaderboard
Top 50 students by XP for the same course and attempt. Phone numbers are hashed (SHA-256) before syncing — only the hash is stored in Supabase, never the raw number. XP syncs every 2 minutes while the app is visible.

### 10. Badges & XP
20+ achievement badges: streaks (3 / 7 / 21 / 50 days), phase completions, mock milestones, score targets. Badges trigger confetti animation + toast. XP levels: Aspirant → Student → Scholar → Achiever → Topper → Champion → Legend.

### 11. YouTube Revision Cards
The night before a test or mock, the app shows a YouTube video card. It calls the YouTube Data API to find a relevant ArivuPro video matched to the chapters being tested — always searching with the ArivuPro channel brand name so only ArivuPro videos surface.

- CA pages → `@ArivuProAcademy`
- CS pages → `@ArivuProCompanySecretary`
- CMA pages → `@ArivuProCMAINDIA`

### 12. Offline Support (PWA)
The app is a Progressive Web App. All 25 pages are cached on first visit via a Service Worker. The app works fully offline — plans, tasks, ticks, and quiz all function without internet. Only leaderboard sync and YouTube cards need a connection.

### 13. Backup & Restore
Students can export their entire progress as a base64 backup code and paste it on a new device. No account required.

### 14. Lead Capture
On first visit, a modal collects name, email, and phone. This is posted to a Google Apps Script endpoint that appends the row to a Google Sheet. The lead is shared across all 25 course pages via a shared `localStorage` key so the student is not asked again.

---

## Data Architecture

### localStorage (on-device, per course)

```
Key: "arivupro-rankroad-" + CFG.id + "-jan27-v2"
     e.g. "arivupro-rankroad-ca-inter-g1-jan27-v2"
```

```javascript
{
  name, phone, email, leadSent,

  plan: {
    attempt, start, hours, subjWeights, chWeights,
    coaching, holidays, frozen, from, remain, mocksDone
  },

  days: {
    "2026-10-05": { t: { "0-0": true, "1-1": false } }
    // t[taskId] = true means ticked
  },

  scores: { "m1-AA": 72, "m2-AA": 75 },   // mock scores
  tests:  { "week-1": 68 },                // weekly test scores
  rating: { "AA-5": 3, "LAW-2": 2 },      // chapter confidence (1–5)
  errs:   { "AA": ["Consolidation entries"], "LAW": [] },
  seenBadges: ["first_step", "hat_trick"]
}
```

### Supabase (cloud, leaderboard only)

**Table: `leaderboard`**

```sql
course       TEXT     -- CFG.id, e.g. "ca-inter-g1"
attempt_id   TEXT     -- e.g. "jan2027"
name         TEXT     -- "John D." (first name + last initial)
phone_hash   TEXT     -- SHA-256 of normalised phone (last 10 digits)
xp           INTEGER
streak       INTEGER
updated_at   TIMESTAMP
UNIQUE(course, attempt_id, phone_hash)
```

**Supabase project:** `https://kwrtajyhifvlasqierkf.supabase.co`

### Question Bank Format

```python
# source/qbank_*.py
QUESTIONS = {
  "SUBJ-chapterNo-unitIndex": [   # e.g. "AA-5-0", "BLE-2-3", "FBLC-1-0"
    {
      "q": "Question text",
      "opts": ["Option A", "Option B", "Option C", "Option D"],
      "ans": 1   # 0-based index of correct answer
    },
    # 6 questions per key
  ]
}
```

**Key format rules:**
- CA Inter / CA Final / CA Foundation: `SUBJECTCODE-chapterNo-unitIndex` (e.g. `AA-5-0`)
- CS Executive: same format, no prefix (e.g. `JIGL-1-0`)
- CS Professional: `CSPRO_` prefix (e.g. `CSPRO_ESG-1-0`)
- CSEET: `CSEET_` prefix (e.g. `CSEET_BC-1-0`)
- CMA: no prefix (e.g. `BLE-1-0`, `FBLC-2-3`, `OMSM-4-1`)

---

## External Integrations

| Service | Purpose | Key/Credential location |
|---|---|---|
| YouTube Data API v3 | Pre-test video cards | `.env` → `YOUTUBE_API_KEY`; injected as `__YT_KEY__` at build time |
| Supabase | Leaderboard sync | `.env` → `SUPABASE_URL`, `SUPABASE_SERVICE_KEY`; anon key hardcoded in template |
| Google Apps Script | Lead capture to Google Sheets | `LEAD_URL` hardcoded in `inter_template.html` |
| Google Fonts | Bricolage Grotesque, Source Sans 3, IBM Plex Mono | CDN, no key needed |
| GitHub Actions | Auto-deploy to SiteGround on push to main | SSH secrets in GitHub repo settings |
| Vercel | Primary hosting | `vercel.json` in project root |

---

## How to Integrate This Into the Bigger App

### What Rank Road provides to the parent app

| Data / Feature | How to access it |
|---|---|
| Student's current plan | `localStorage["arivupro-rankroad-" + courseId + "-jan27-v2"]` → `.plan` |
| Today's tasks | Same key → `.days[today].t` (task IDs and tick state) |
| Completed chapters | Same key → `.days` aggregated, or `.plan.remain` |
| XP and streak | Computed from `.days` tick data, or read from Supabase `leaderboard` |
| Chapter ratings (confidence) | Same key → `.rating` |
| Error log | Same key → `.errs` |
| Mock scores | Same key → `.scores` |
| Course identity | `CFG.id` — available as global in every page |
| All chapter/unit names | `PLAN.syl` — the full syllabus tree, available as global |
| Today's chapters being studied | `DAYS[todayIndex].keys` |

### Integration points for new features

| Feature you're building | Hook into Rank Road here |
|---|---|
| AI evaluation of mock answers | Read `S.scores` after mock; write AI feedback back to `S.errs` |
| Question paper generation | Use `PLAN.syl[subject]` to know which chapters are due; filter by `S.plan.remain` for incomplete ones |
| PYQ / MTP / RTP surfacing | Match PYQ unit keys (all end with `PYQ` label in `PLAN.syl`) to `DAYS[today].keys` |
| Mentor session scheduling | Read `PLAN.days` to find free slots (days with < 4h planned) |
| Push notifications | Read `DAYS[tomorrow]` to get tomorrow's subject list; send reminder |
| Progress dashboard | Aggregate `.days` ticks across all 25 course localStorage keys |
| Cross-device sync | Supabase already syncs XP/streak; extend the `leaderboard` table or add a `progress` table with the full `S` blob |
| Adaptive difficulty | Read `S.rating` (chapter confidence scores) + `S.errs` to identify weak areas |

### Recommended integration architecture

```
Parent App (your project)
├── Auth layer                 ← students log in here
├── Course selection           ← routes to Rank Road page by CFG.id
├── Rank Road (this project)   ← embedded as iframe OR merged codebase
│   ├── plan engine            ← runs in browser, no server
│   ├── localStorage           ← primary data store (on device)
│   └── Supabase               ← leaderboard sync
├── AI Evaluation service      ← reads S.scores, writes to S.errs
├── Question Paper Generator   ← reads PLAN.syl + S.plan.remain
├── PYQ / MTP / RTP library    ← cross-referenced with DAYS[today].keys
└── Analytics dashboard        ← reads Supabase + aggregated localStorage
```

---

## Important Technical Rules (Do Not Break These)

1. **Never rename the localStorage key format** — `"arivupro-rankroad-" + CFG.id + "-jan27-v2"`. Changing it orphans all existing student data.
2. **Never stage or commit `excel/*.xlsx` files** — they are generated output, not source of truth.
3. **Never touch live Supabase data directly** in development — use a separate test project.
4. **Never run `build_site.py`** — it uses an older `foundation_template.html`. Run the individual build scripts instead.
5. **Bump `sw.js` VERSION string** (`rankroad-v4`, `rankroad-v5`, etc.) after every deploy that changes page content — otherwise students' browsers serve stale cached pages.
6. **Task IDs are position-based** — if you reorder tasks on a day in the plan engine, existing ticks map to the wrong tasks. Add tasks; never reorder or delete.
7. **Phone numbers are never stored raw** — only SHA-256 hashes go to Supabase. Keep it that way.
8. **The YouTube API key is restricted by Referer** — only works from the production domain. Local dev gets no video (graceful fallback to search link).

---

## File Map for the Integrating Agent

| File | What it is | When you need it |
|---|---|---|
| `source/inter_template.html` | Master template — all app logic lives here | Changing any feature, UI, or algorithm |
| `source/inter_data.py` | CA Inter syllabus (chapters, units, hours) | Updating CA Inter syllabus |
| `source/cma_data.xlsx` | CMA syllabus (all levels) | Updating CMA syllabus or exam dates |
| `source/cs_executive_data.xlsx` | CS Executive syllabus | Updating CS Executive |
| `source/qbank_*.py` | Question banks (14 files, 5,694 Qs) | Adding/editing MCQs |
| `source/build_utils.py` | Shared build helpers (`load_qbank`, `get_yt_key`) | Adding a new build script |
| `source/*_build.py` | Per-family build scripts | Rebuilding after any change |
| `site/sw.js` | Service worker | Bumping cache version after deploy |
| `site/*/index.html` | Built output — 25 pages | Do not edit directly; always rebuild from source |
| `.env` | API keys (YouTube, Supabase) | Adding new API integrations |
| `vercel.json` | Hosting config | Deployment routing changes |
| `.github/workflows/` | CI/CD — auto-deploy on push | Adding new deploy targets |

---

## Current Status

| Area | Status |
|---|---|
| CA pages (Foundation, Inter, Final) | ✅ Live — full question banks, all features |
| CS pages (CSEET, Executive, Professional) | ✅ Live — full question banks, all features |
| CMA Foundation | ✅ Live — 103 keys, 618 questions |
| CMA Inter (G1, G2, Both) | ✅ Live — 355 keys, 2,130 questions |
| CMA Final (G3, G4 variants) | ⚠️ Live but no question bank yet — quiz cards empty |
| YouTube cards | ✅ Fixed — always searches ArivuPro channel by brand name |
| Leaderboard | ✅ Live — Supabase sync, phone hashing |
| Offline / PWA | ✅ All 25 pages cached by service worker |
| CI/CD | ✅ GitHub → SiteGround auto-deploy on push to main |

---

*Last updated: December 2026. Source repo: github.com/ArivuTechTeam/rank-road*
