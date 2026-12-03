"""
CA Final planning engine.

Produces JSON files matching the inter_template.html format exactly:
  PLAN.syl   — syllabus with scaled unit hours
  PLAN.cfg   — attempts, tiers, mockCycles, presets, levels, tips, etc.

Output (source/):
  plan_ca_final_g1.json    Group 1 (FR, AFM, AUD)
  plan_ca_final_g2.json    Group 2 (DT, IDT, IBS)
  plan_ca_final_both.json  Both Groups

Usage:
    cd source
    python ca_final_gen.py
"""
import json, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

from ca_final_data_loader import SUBJECTS, PAPERS, GROUP_MAP, ATTEMPTS, CH, IMP

PAPER_TIME = {
    "FR":  "3 h + 15 min reading time, 100 marks",
    "AFM": "3 h + 15 min reading time, 100 marks",
    "AUD": "3 h + 15 min reading time, 100 marks",
    "DT":  "3 h + 15 min reading time, 100 marks",
    "IDT": "3 h + 15 min reading time, 100 marks",
    "IBS": "4 h (open book), 100 marks — attempt any 4 of 5 case studies",
}

PRIO = {"High": 1.25, "Medium": 1.0, "Low": 0.75}
TARGET = {"FR": 170, "AFM": 135, "AUD": 120, "DT": 190, "IDT": 140, "IBS": 60}
RAW = {s: sum(h * PRIO.get(IMP[s][no][1], 1.0) for no, _, us in CH[s] for _, h in us) for s in CH}
SW = {s: TARGET[s] / RAW[s] for s in CH}


def make_syl(papers):
    syl = {}
    for s in papers:
        chs = []
        for no, name, units in CH[s]:
            marks, priority = IMP[s][no]
            w = PRIO.get(priority, 1.0) * SW[s]
            u = [[desc, round(h * w * 4) / 4] for desc, h in units]
            chs.append({"no": no, "n": name, "pr": priority, "marks": marks, "u": u})
        syl[s] = chs
    return syl


def make_attempts(papers):
    import datetime
    TODAY = datetime.date.today().isoformat()
    out = []
    for att in ATTEMPTS:
        dates = {p: att["dates"][p] for p in papers if p in att["dates"]}
        if not dates:
            continue
        first_exam = min(dates.values())
        # defaultStart must never be null — template crashes on start.slice()
        ds = att["defaultStart"]
        if not ds:
            # past attempts: use exam date minus 120 days as a safe fallback
            import datetime as dt
            d = dt.date.fromisoformat(first_exam) - dt.timedelta(120)
            ds = d.isoformat()
        out.append({
            "id":           att["id"],
            "label":        att["label"],
            "confirmed":    att["confirmed"],
            "defaultStart": ds,
            "source":       "Estimated — verify at icai.org",
            "restudy":      att.get("restudy", []),
            "dates":        dates,
        })
    # Sort so the first upcoming attempt is first (template defaults to attempts[0])
    out.sort(key=lambda a: min(a["dates"].values()))
    # Move the best default to front: first attempt whose first exam is in the future
    future = [a for a in out if min(a["dates"].values()) >= TODAY]
    past   = [a for a in out if min(a["dates"].values()) <  TODAY]
    return future + past


def make_tiers():
    # [weekday, saturday, sunday]
    return {
        "full": {
            "far": [10, 10, 5],
            "3":   [11, 11, 5.5],
            "2":   [12, 12, 6],
            "1":   [12, 12, 6],
        },
        "college": {
            "far": [4,  7,  7],
            "3":   [4,  7,  7],
            "2":   [4,  8,  8],
            "1":   [8,  10, 10],
        },
        "working": {
            "far": [3,  5,  8],
            "3":   [3,  5,  8],
            "2":   [3,  6,  9],
            "1":   [6,  8,  10],
        },
    }


PRESETS = [
    {"id": "full",    "name": "Full-time (recommended)", "desc": "Articleship completed or on study leave"},
    {"id": "college", "name": "Part-time / articleship", "desc": "Office hours on weekdays, intensive on weekends"},
    {"id": "working", "name": "Working professional",    "desc": "Limited weekday hours, more on weekends"},
]

LEVELS = [
    [0,     "Aspirant"],
    [500,   "Student"],
    [1500,  "Scholar"],
    [3000,  "Achiever"],
    [6000,  "Topper"],
    [10000, "Champion"],
    [20000, "Legend"],
]

TIPS_G1 = [
    "Quote the standard. Every CA Final answer must cite the Ind AS / AS number before applying it.",
    "FR: Ind AS consolidation and financial instruments are the highest-weight, most-tested areas. Master the formats.",
    "AFM: Every topic has a formula. Build a 2-page formula sheet from Day 1 and add to it each session.",
    "AUD: SA knowledge alone is not enough — apply it to the scenario. Practice applying SA → facts → conclusion.",
    "One-page summary sheet per chapter: build it as you study, refine after every revision.",
    "The Error Log is your most valuable revision tool. Every mistake in a mock is a likely exam question.",
    "Target 55+ per paper to absorb the unexpected — CA Final mark schemes can be unpredictable.",
    "ICAI Study Material + past 4 attempts of PYQs + RTPs + MTPs — no other source needed for 55+.",
    "Morning Recap (30–45 min, closed-book): recall yesterday before opening any book.",
    "Attempt presentation: headings, working notes, formats — examiners scan, not read.",
]

TIPS_G2 = [
    "DT from May 2027: Income-tax Act 2025 applies. If you studied under Act 1961, re-study changed chapters.",
    "DT: Computation formats must be memorised. Work through 10 full computations per week in Phase 1.",
    "IDT: GST is integrated — levy + ITC + returns link together. Map the flow, then learn the exceptions.",
    "IBS is open-book. Build a personal index before exam day — navigation speed determines your score.",
    "One-page summary sheet per chapter: build it as you study, refine after every revision.",
    "The Error Log is your most valuable revision tool. Every mistake in a mock is a likely exam question.",
    "Target 55+ per paper to absorb the unexpected — CA Final mark schemes can be unpredictable.",
    "ICAI Study Material + past 4 attempts of PYQs + RTPs + MTPs — no other source needed for 55+.",
    "Morning Recap (30–45 min, closed-book): recall yesterday before opening any book.",
    "Practice 2–3 past IBS papers under timed open-book conditions before the final exam.",
]

TIPS_BOTH = [
    "Passing both groups in a single attempt makes you eligible for the ICAI All-India Rank / merit list.",
    "Rotate subjects daily: alternate FR/AFM/AUD with DT/IDT/IBS blocks to avoid burnout.",
    "DT from May 2027: Income-tax Act 2025 applies. If you studied under Act 1961, re-study changed chapters.",
    "IBS is open-book. Build a personal index from Month 1 — 5 min per session, saves 30 min in the exam.",
    "One-page summary sheet per chapter: build it as you study, refine after every revision.",
    "The Error Log is your most valuable revision tool. Every mistake in a mock is a likely exam question.",
    "Quote the standard. Every CA Final answer must cite Ind AS / SA / section before applying it.",
    "AFM: Build a 2-page formula sheet from Day 1.",
    "FR: Ind AS consolidation and financial instruments are the most-tested areas — master the formats.",
    "Target 55+ per paper across all 6 papers.",
]

SPECIAL = {
    "g1": [
        ["IndAS",  "Ind AS Expert",   "FR Ch 5 – Ind AS on Assets: every unit ticked",          "FR-5"],
        ["AFM",    "FM Wizard",       "AFM Ch 1 & Ch 6 – Overview + Derivatives: every unit",    "AFM-6"],
    ],
    "g2": [
        ["Tax",    "Tax Pro",         "DT Ch 5 – Capital Gains + Ch 10 – International Tax",     "DT-10"],
        ["GST",    "GST Specialist",  "IDT Ch 1 – GST Basics + Ch 5 – Input Tax Credit",         "IDT-5"],
    ],
    "both": [
        ["IndAS",  "Ind AS Expert",   "FR Ch 5 – Ind AS on Assets: every unit ticked",           "FR-5"],
        ["Tax",    "Tax Pro",         "DT Ch 5 – Capital Gains + Ch 10 – International Tax",     "DT-10"],
    ],
}

DAY_BEFORE = {
    "FR":  ["DAY BEFORE PAPER 1 – FR only: Ind AS summary sheet, Group accounts formats; 10 case-scenario MCQs timed",
            "Stop by 8 pm. Pack admit card, calculator, pens. Sleep 8 h"],
    "AFM": ["DAY BEFORE PAPER 2 – AFM only: formula sheet top-to-bottom recall; 10 timed computation problems",
            "Stop by 8 pm. Rest."],
    "AUD": ["DAY BEFORE PAPER 3 – AUD only: SA reference list, CARO/UDIN checklist; 2 ethics case-scenarios",
            "Stop by 8 pm. Rest."],
    "DT":  ["DAY BEFORE PAPER 4 – DT only: computation formats + DTAA/transfer pricing key provisions; timed problems",
            "Stop by 8 pm. Rest."],
    "IDT": ["DAY BEFORE PAPER 5 – IDT only: GST flowchart + Customs valuation; 2 timed problems",
            "Stop by 8 pm. Rest."],
    "IBS": ["DAY BEFORE PAPER 6 – IBS only: open-book index ready; skim SPOM Set A/B notes; 1 timed case-study",
            "Stop by 8 pm. Rest."],
}

FINAL_PRE = {
    "g1": [
        [["FR",  6, "FINAL REVISION – FR: Ind AS quick reference, consolidation formats, financial instruments; 10 MCQs timed"],
         ["AFM", 6, "FINAL REVISION – AFM: formula sheet (all chapters), derivatives pricing, portfolio theory; timed problems"]],
        [["AUD", 6, "FINAL REVISION – AUD: SA reference list, CARO/UDIN/NOCLAR checklist; ethics case-scenarios"],
         ["FR",  6, "FINAL REVISION – FR: weak chapters + consolidation practice"]],
        [["AFM", 6, "FINAL REVISION – AFM: capital budgeting + forex + mergers; timed computation"],
         ["AUD", 6, "FINAL REVISION – AUD: weak SAs + professional ethics scenarios"]],
    ],
    "g2": [
        [["DT",  6, "FINAL REVISION – DT: residential status, PGBP, capital gains, international tax; computation problems"],
         ["IDT", 6, "FINAL REVISION – IDT: GST levy + ITC + returns + refunds chart; Customs valuation"]],
        [["IBS", 6, "FINAL REVISION – IBS: SPOM Set A/B case-study templates; open-book index"],
         ["DT",  6, "FINAL REVISION – DT: weak chapters + TDS/advance tax; transfer pricing"]],
        [["IDT", 6, "FINAL REVISION – IDT: GST place of supply + exemptions + E-way bill; Customs procedures"],
         ["IBS", 6, "FINAL REVISION – IBS: practice 2 past IBS papers under timed open-book conditions"]],
    ],
    "both": [
        [["FR",  5, "FINAL REVISION – FR: Ind AS summary + consolidation formats; 10 MCQs"],
         ["DT",  5, "FINAL REVISION – DT: computation formats + DTAA; timed problems"]],
        [["AFM", 5, "FINAL REVISION – AFM: full formula sheet recall; timed computations"],
         ["IDT", 5, "FINAL REVISION – IDT: GST chart + Customs; timed problems"]],
        [["AUD", 5, "FINAL REVISION – AUD: SA list + ethics checklist; case-scenarios"],
         ["IBS", 5, "FINAL REVISION – IBS: open-book index; 1 timed case-study"]],
    ],
}

CONFIGS = {
    "g1": dict(
        id="ca-final-g1",
        title="CA Final Group 1",
        short="CA Final Group I",
        papers=["FR", "AFM", "AUD"],
        blocks=[["FR", "AFM"], ["AUD", "AUD"]],
        bench=50,
        benchLabel="Pass zone (50%+ aggregate, 40+ per paper)",
        note="CA Final pass criteria: 40+ marks in each paper AND 50%+ aggregate per group. This plan targets 55+ per paper.",
        tips=TIPS_G1,
    ),
    "g2": dict(
        id="ca-final-g2",
        title="CA Final Group 2",
        short="CA Final Group II",
        papers=["DT", "IDT", "IBS"],
        blocks=[["DT", "IDT"], ["IBS", "IBS"]],
        bench=50,
        benchLabel="Pass zone (50%+ aggregate, 40+ per paper)",
        note="CA Final pass criteria: 40+ marks in each paper AND 50%+ aggregate per group. DT from May 2027: Income-tax Act 2025 applies. IBS is an open-book case-study paper.",
        tips=TIPS_G2,
    ),
    "both": dict(
        id="ca-final-both",
        title="CA Final Both Groups",
        short="CA Final Both Groups",
        papers=["FR", "AFM", "AUD", "DT", "IDT", "IBS"],
        blocks=[["FR", "AFM"], ["AUD", "DT"], ["IDT", "IBS"]],
        bench=50,
        benchLabel="Pass zone (50%+ per group, 40+ per paper)",
        note="Passing both groups in a single attempt makes you eligible for the ICAI All-India Rank / merit list. DT from May 2027: Income-tax Act 2025 applies. IBS is open-book.",
        tips=TIPS_BOTH,
    ),
}


def build_plan(pid):
    C      = CONFIGS[pid]
    papers = C["papers"]
    syl    = make_syl(papers)
    atts   = make_attempts(papers)

    cfg = {
        "id":          C["id"],
        "title":       C["title"],
        "short":       C["short"],
        "bench":       C["bench"],
        "benchLabel":  C["benchLabel"],
        "note":        C["note"],
        "subjects":    papers,
        "papers": [
            {
                "code": p,
                "name": PAPERS[p][0],
                "subs": [p],
                "dur":  4 if p == "IBS" else 3,
                "time": PAPER_TIME[p],
            }
            for p in papers
        ],
        "blocks":      C["blocks"],
        "mockCycles":  [[p] for p in papers] * 3,
        "examEvening": {},
        "r1": "REVISION 1: re-read concept notes, re-solve ICAI study material illustrations, PYQs (last 4 attempts), RTP",
        "r2": "REVISION 2: one-page summary sheet, MTP questions, timed practice, weak-area fix",
        "testDesc": "ICAI pattern: case-scenario based questions + computational / descriptive problems from this week's chapters",
        "special":    SPECIAL[pid],
        "presets":    PRESETS,
        "levels":     LEVELS,
        "tips":       C["tips"],
        "finalPre":   FINAL_PRE[pid],
        "dayBefore":  {p: DAY_BEFORE[p] for p in papers},
        "attempts":   atts,
        "tiers":      make_tiers(),
    }

    # mockCycles must be list-of-lists-of-lists: [[["FR"], ["AFM"], ...], ...]
    cfg["mockCycles"] = [[[p] for p in papers]] * 3

    plan  = {"cfg": cfg, "syl": syl}
    fname = f"plan_ca_final_{pid}.json"
    with open(fname, "w", encoding="utf-8") as f:
        json.dump(plan, f, ensure_ascii=False, separators=(",", ":"))
    size = os.path.getsize(fname) // 1024
    total_h = sum(h for v in syl.values() for ch in v for _, h in ch["u"])
    print(f"  {fname}  ({size} KB)  {len(atts)} attempts  {sum(len(v) for v in syl.values())} chapters  {total_h:.0f}h syl")
    return fname


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    print("Building CA Final plans …")
    for pid in ["g1", "g2", "both"]:
        build_plan(pid)
    print("Done.")
