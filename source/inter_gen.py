"""
CA Intermediate planning engine.

Produces JSON files matching the inter_template.html format exactly:
  PLAN.syl   — syllabus with scaled unit hours
  PLAN.cfg   — attempts, tiers, mockCycles, presets, levels, tips, etc.

Output (source/):
  plan_inter_g1.json    Group 1 (AA, LAW, TAX)
  plan_inter_g2.json    Group 2 (CMA, AUD, FMSM)
  plan_inter_both.json  Both Groups

Usage:
    cd source
    python inter_gen.py
"""
import json, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

from inter_data import SUBJECTS, PAPERS, PAPER_TIME, CH, IMP

PAPER_TIME_MAP = {
    "AA":   "3 h, 100 marks (30 MCQs + 70 descriptive); reading time 1:45 pm",
    "LAW":  "3 h, 100 marks (30 MCQs + 70 descriptive); reading time 1:45 pm",
    "TAX":  "3 h, 100 marks (30 MCQs + 70 descriptive) – IT 50 + GST 50; reading time 1:45 pm",
    "CMA":  "3 h, 100 marks (30 MCQs + 70 descriptive); reading time 1:45 pm",
    "AUD":  "3 h, 100 marks (30 MCQs + 70 descriptive); reading time 1:45 pm",
    "FMSM": "3 h, 100 marks (30 MCQs + 70 descriptive) – FM 50 + SM 50; reading time 1:45 pm",
}

PRIO = {"High": 1.25, "Medium": 1.0, "Low": 0.75}
TARGET = {"AA": 100, "LAW": 80, "IT": 57, "GST": 45, "CMA": 100, "AUD": 80, "FM": 57, "SM": 38}
RAW = {s: sum(h * PRIO.get(IMP[s][no][1], 1.0) for no, _, us in CH[s] for _, h in us) for s in CH}
SW = {s: TARGET[s] / RAW[s] for s in CH}


def make_syl(subs):
    syl = {}
    for s in subs:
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
        ds = att["defaultStart"]
        if not ds:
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
    out.sort(key=lambda a: min(a["dates"].values()))
    future = [a for a in out if min(a["dates"].values()) >= TODAY]
    past   = [a for a in out if min(a["dates"].values()) <  TODAY]
    return future + past


def make_tiers():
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
    {"id": "full",    "name": "Full-time (recommended)", "desc": "Articleship not started or on study leave"},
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

ATTEMPTS = [
    {
        "id":           "jan2027",
        "label":        "January 2027",
        "confirmed":    True,
        "defaultStart": "2026-10-01",
        "restudy":      [],
        "dates": {
            "AA":   "2027-01-02",
            "LAW":  "2027-01-04",
            "TAX":  "2027-01-06",
            "CMA":  "2027-01-08",
            "AUD":  "2027-01-10",
            "FMSM": "2027-01-12",
        },
    },
    {
        "id":           "may2027",
        "label":        "May 2027",
        "confirmed":    False,
        "defaultStart": "2027-01-15",
        "restudy":      [],
        "dates": {
            "AA":   "2027-05-03",
            "LAW":  "2027-05-05",
            "TAX":  "2027-05-07",
            "CMA":  "2027-05-09",
            "AUD":  "2027-05-11",
            "FMSM": "2027-05-13",
        },
    },
]

TIPS_G1 = [
    "Advanced Accounting (AA): AS-based numericals dominate the paper. For every AS, build one format card (journal entries, BS presentation, computation) and one summary sheet.",
    "LAW: Case questions need a 4-step answer — Provision → Facts → Application → Conclusion. Section numbers must be quoted exactly.",
    "TAX: Split the 3-hour paper 90/90 min (IT then GST). Within each, solve MCQs first (35 min), then computation questions.",
    "Income Tax: computation formats must be memorised. Work through 10 full TI computations per week in Phase 1.",
    "GST: map the full supply chain — levy, exemption, ITC, place of supply — before learning exceptions.",
    "One-page summary sheet per chapter: build it during session recaps, refine after every revision.",
    "Error Log is your most valuable revision tool. Every mistake in a mock is a likely exam question.",
    "Target 70+ per paper for exemption eligibility. 70+ in every paper = distinction aggregate.",
    "ICAI Study Material + past 6 attempts of PYQs + RTPs + MTPs — no other source needed.",
    "Morning Recap (30–45 min, closed-book): recall yesterday's topics before opening any book.",
]

TIPS_G2 = [
    "Costing (CMA): numerical paper — variance formula sheet, process costing formats, CVP decisions must be ready before the exam.",
    "Auditing (AUD): theory paper — SA number → objective → key requirement is the minimum recall target for every SA.",
    "FMSM: FM is numerical (50 marks), SM is theory/case (50 marks). FM formulas first; SM models applied to cases.",
    "CMA: 30 MCQs (30 marks) reward formula recall. 10 timed MCQs per chapter in Revision 1.",
    "AUD case answers: SA reference → apply to scenario → reach a conclusion. Generic answers score low.",
    "SM: use Porter / BCG / Ansoff / value chain in case scenarios — name the model, apply the framework, conclude.",
    "One-page summary sheet per chapter: build it during session recaps, refine after every revision.",
    "Error Log is your most valuable revision tool. Every mistake in a mock is a likely exam question.",
    "Target 70+ per paper for exemption eligibility. 70+ in every paper = distinction aggregate.",
    "ICAI Study Material + past 6 attempts of PYQs + RTPs + MTPs — no other source needed.",
]

TIPS_BOTH = [
    "AIR (All-India Rank) is awarded only to candidates who pass both groups in the same attempt. Toppers score 70–85% across all 6 papers.",
    "Rotate between Group I and Group II subjects daily to avoid burnout — do not spend a full week on only one group.",
    "AA: AS-based numericals dominate. Build one format card and one summary sheet per AS.",
    "LAW: 4-step case answers (Provision → Facts → Application → Conclusion); quote section numbers exactly.",
    "TAX: split 90/90 min in the paper (IT then GST); MCQs first within each half.",
    "CMA: variance formula sheet must be memorised. Work through 10 numericals per chapter in Phase 1.",
    "AUD: SA number → objective → key requirement for every SA in your summary sheet.",
    "FMSM: FM is numerical, SM is case-based. FM formulas and SM models (Porter, BCG, Ansoff) are exam currency.",
    "One-page summary sheet per chapter: build it during session recaps, refine after every revision.",
    "Error Log is your most valuable revision tool. Every mistake in a mock is a likely exam question.",
]

SPECIAL = {
    "g1": [
        ["PGBP", "Heads Conquered",  "Income Tax Ch 3 – every head of income ticked",          "IT-3"],
        ["AS",   "Standards Set",    "Advanced Accounting Ch 5 – all assets-based AS ticked",   "AA-5"],
    ],
    "g2": [
        ["VAR",  "Variance Virtuoso","Costing Ch 13 – Standard Costing: every unit ticked",     "CMA-13"],
        ["SA",   "Evidence Expert",  "Auditing Ch 4 – Audit Evidence: every unit ticked",       "AUD-4"],
    ],
    "both": [
        ["PGBP", "Heads Conquered",  "Income Tax Ch 3 – every head of income ticked",          "IT-3"],
        ["VAR",  "Variance Virtuoso","Costing Ch 13 – Standard Costing: every unit ticked",    "CMA-13"],
    ],
}

DAY_BEFORE = {
    "AA":   ["DAY BEFORE PAPER 1 – AA only: every AS summary sheet, then formats (Schedule III, cash flow, amalgamation, AS 21, branch); 30 MCQs timed",
             "Stop by 8 pm. Pack admit card, calculator, pens. Sleep 8 h"],
    "LAW":  ["DAY BEFORE PAPER 2 – LAW only: section list + time limits sheet; landmark provisions per chapter; 30 MCQs timed",
             "Stop by 8 pm. Rest."],
    "TAX":  ["DAY BEFORE PAPER 3 – TAX only: IT computation formats + GST charts; amendments list; 30 MCQs timed",
             "Stop by 8 pm. Rest."],
    "CMA":  ["DAY BEFORE PAPER 4 – CMA only: formula sheet (all chapters); process costing & variance formats; 30 MCQs timed",
             "Stop by 8 pm. Pack admit card, calculator, pens. Sleep 8 h"],
    "AUD":  ["DAY BEFORE PAPER 5 – AUD only: SA summaries (number → objective → requirement), reporting formats, ethics clauses; 30 MCQs",
             "Stop by 8 pm. Rest."],
    "FMSM": ["DAY BEFORE PAPER 6 – FM formula sheet + SM mind-maps (Porter, BCG, Ansoff, value chain); 30 MCQs timed",
             "Stop by 8 pm. Rest."],
}

FINAL_PRE = {
    "g1": [
        [["AA",  6, "FINAL REVISION – AA: all AS summaries + formats (Schedule III, amalgamation, consolidation); 10 MCQs timed"],
         ["LAW", 6, "FINAL REVISION – LAW: section list per chapter, time limits & numbers sheet; 2 case questions per chapter"]],
        [["IT",  6, "FINAL REVISION – IT: PGBP & capital gains computations, deductions table, comprehensive TI computation (1 full question)"],
         ["GST", 6, "FINAL REVISION – GST: supply/exemption/ITC case questions; value & place of supply charts; payment & returns due dates"]],
        [["AA",  7, "FINAL REVISION – AA weak chapters (from Chapter Master ratings) + Mock 3 errors"],
         ["LAW", 5, "FINAL REVISION – LAW weak chapters + General Clauses, Interpretation, FEMA summaries"]],
    ],
    "g2": [
        [["CMA", 6, "FINAL REVISION – CMA: variance formula sheet, process costing & marginal costing formats; 1 full question each from Ch 10, 13, 14"],
         ["AUD", 6, "FINAL REVISION – AUD: SA list (number → objective → key requirement), CARO/report formats, ethics clauses"]],
        [["FM",  6, "FINAL REVISION – FM: formula sheet (cost of capital, leverage, capital budgeting, WC); 1 numerical per chapter"],
         ["SM",  6, "FINAL REVISION – SM: chapter mind-maps, models (Porter, BCG, Ansoff, value chain) with one case application each"]],
        [["CMA", 5, "FINAL REVISION – CMA weak chapters + standard costing reconciliation"],
         ["AUD", 7, "FINAL REVISION – AUD weak SAs + professional ethics scenarios"]],
    ],
    "both": [
        [["AA",  5, "FINAL REVISION – AA: AS summaries + formats (Schedule III, amalgamation, consolidation)"],
         ["LAW", 5, "FINAL REVISION – LAW: section list + time limits sheet; 2 case questions per chapter"]],
        [["TAX", 7, "FINAL REVISION – TAX: IT computation formats + GST charts and amendments"],
         ["CMA", 5, "FINAL REVISION – CMA: formula sheet (keep it warm for 8 Jan)"]],
        [["AUD", 5, "FINAL REVISION – AUD: SA list + ethics checklist; case-scenarios"],
         ["FMSM",5, "FINAL REVISION – FM formula sheet + SM mind-maps; 30 MCQs"]],
    ],
}

CONFIGS = {
    "g1": dict(
        id="ca-inter-g1",
        title="CA Intermediate Group 1",
        short="CA Inter Group I",
        papers=["AA", "LAW", "TAX"],
        subs=["AA", "LAW", "IT", "GST"],
        blocks=[["AA", "LAW"], ["IT", "GST"]],
        bench=70,
        benchLabel="Exemption/distinction zone (70+)",
        note="Single-group candidates are not eligible for the ICAI All-India Rank. This plan targets 70+ per paper: exemption in every paper and a distinction-level aggregate.",
        tips=TIPS_G1,
    ),
    "g2": dict(
        id="ca-inter-g2",
        title="CA Intermediate Group 2",
        short="CA Inter Group II",
        papers=["CMA", "AUD", "FMSM"],
        subs=["CMA", "AUD", "FM", "SM"],
        blocks=[["CMA", "AUD"], ["FM", "SM"]],
        bench=70,
        benchLabel="Exemption/distinction zone (70+)",
        note="Single-group candidates are not eligible for the ICAI All-India Rank. This plan targets 70+ per paper: exemption in every paper and a distinction-level aggregate.",
        tips=TIPS_G2,
    ),
    "both": dict(
        id="ca-inter-both",
        title="CA Intermediate Both Groups",
        short="CA Inter Both Groups",
        papers=["AA", "LAW", "TAX", "CMA", "AUD", "FMSM"],
        subs=["AA", "LAW", "IT", "GST", "CMA", "AUD", "FM", "SM"],
        blocks=[["AA", "LAW"], ["IT", "GST"], ["CMA", "AUD"], ["FM", "SM"]],
        bench=70,
        benchLabel="Rank zone (70+ per paper, ~420+/600)",
        note="AIR is awarded only to candidates who pass both groups in the same attempt. This plan targets 70+ in every paper (420/600) as the floor for a rank.",
        tips=TIPS_BOTH,
    ),
}


def build_plan(pid):
    C      = CONFIGS[pid]
    papers = C["papers"]
    subs   = C["subs"]
    syl    = make_syl(subs)
    atts   = make_attempts(papers)

    cfg = {
        "id":          C["id"],
        "title":       C["title"],
        "short":       C["short"],
        "bench":       C["bench"],
        "benchLabel":  C["benchLabel"],
        "note":        C["note"],
        "subjects":    subs,
        "papers": [
            {
                "code": p,
                "name": PAPERS[p][0],
                "subs": PAPERS[p][1],
                "dur":  3,
                "time": PAPER_TIME_MAP[p],
            }
            for p in papers
        ],
        "blocks":      C["blocks"],
        "mockCycles":  [[[p] for p in papers]] * 3,
        "examEvening": {},
        "r1": "REVISION 1: re-read concept notes, re-solve ICAI study material illustrations, PYQs (last 6 attempts), RTP; 10 case-scenario MCQs per chapter",
        "r2": "REVISION 2: one-page summary sheet, MTP questions, timed MCQ drill, weak-area fix",
        "testDesc": "ICAI pattern: ~30% case-scenario MCQs + descriptive/numerical questions from this week's chapters",
        "special":    SPECIAL[pid],
        "presets":    PRESETS,
        "levels":     LEVELS,
        "tips":       C["tips"],
        "finalPre":   FINAL_PRE[pid],
        "dayBefore":  {p: DAY_BEFORE[p] for p in papers},
        "attempts":   atts,
        "tiers":      make_tiers(),
    }

    plan  = {"cfg": cfg, "syl": syl}
    fname = f"plan_inter_{pid}.json"
    with open(fname, "w", encoding="utf-8") as f:
        json.dump(plan, f, ensure_ascii=False, separators=(",", ":"))
    size = os.path.getsize(fname) // 1024
    total_h = sum(h for v in syl.values() for ch in v for _, h in ch["u"])
    print(f"  {fname}  ({size} KB)  {len(atts)} attempts  {sum(len(v) for v in syl.values())} chapters  {total_h:.0f}h syl")
    return fname


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    print("Building CA Intermediate plans …")
    for pid in ["g1", "g2", "both"]:
        build_plan(pid)
    print("Done.")
