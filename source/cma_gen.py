"""
CMA India planning engine — adapted from cs_gen.py (same engine, same JSON shape).

One plan per page (11 pages). For each: plan_<id>.json (read by the web app) and an
Excel timetable in ../excel/.

  cma-foundation                  Foundation (4 papers, all on one day)
  cma-inter-g1 / -g2 / -both      Inter Group I / Group II / both groups
  cma-final-g3                    Final Group III
  cma-final-g4-<e>  / -both-<e>   Final Group IV / both groups, for elective <e>
                                  (<e> = spmbv | rmbi | ents  ->  Paper 20A | 20B | 20C)

Data comes from cma_data.xlsx via cma_data_loader.py.
The June 2027 dates in cma_data.xlsx are TENTATIVE (ICMAI had not published them);
Dec 2027 and June 2028 are estimates — see ATTEMPT_START below.

Usage:
    cd source
    python cma_gen.py                          # all 11 plans
    python cma_gen.py cma-inter-g1             # one plan
"""
import sys, json, re, datetime as dt, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

from cma_data_loader import SUBJECTS, PAPERS, GROUP_MAP, CH, IMP, SECTIONS

D   = dt.date
P   = "PYQ + RTP/MTP practice"

def dr(a, b):
    d = a
    while d <= b:
        yield d; d += dt.timedelta(1)


# ──────────────────────────────────────────────────────────────────────────────
# Plan configs — built from rules, because the 11 CMA pages share one calendar shape.
#
# ICMAI exam shape (June/Dec): Inter and Final papers run on 8 consecutive days, alternating
# Group I/III (days 1,3,5,7) and Group II/IV (days 2,4,6,8). Foundation: all 4 papers on one day.
# Baseline calendar below is counted back from the first paper of each plan.
# ──────────────────────────────────────────────────────────────────────────────
LEVEL = {}
for _c in ("FBLC", "FFCA", "FBMS", "FBEM"): LEVEL[_c] = "fnd"
for _c in ("BLE", "FA", "DITX", "COSA", "OMSM", "CAA", "FMDA", "MA"): LEVEL[_c] = "inter"
for _c in ("CEL", "SFM", "DIT", "SCM", "CMAD", "CFR", "ITLP", "SPMBV", "RMBI", "ENTS"): LEVEL[_c] = "final"

DUR = {"fnd": 1, "inter": 3, "final": 3}          # hours per paper
PAPER_TIME = {
    "fnd":   "50 MCQs x 2 marks, 100 marks, 1 h, no negative marking",
    "inter": "3 h, 100 marks: 30 MCQs + 5 of 7 descriptive questions",
    "final": "3 h, 100 marks: 30 MCQs + 5 of 7 descriptive questions",
}
SLOT = {  # session time shown in the exam-day / mock text
    "fnd":   "papers 1–2: 10:00 am–12:00 noon · papers 3–4: 2:00–4:00 pm",
    "inter": "2:00–5:00 pm",
    "final": "10:00 am–1:00 pm",
}
START_HHMM = {"fnd": "10:00", "inter": "14:00", "final": "10:00"}
EXAM_PRE = {
    "fnd":   "Light skim of one-page summaries only (max 1 h); reach the centre by 9:15 am — the first session starts at 10:00 am, the second at 2:00 pm",
    "inter": "Morning: 1.5 h light skim of summary sheets only; reach the centre by 1:15 pm (paper 2:00–5:00 pm)",
    "final": "Light skim of summary sheets after an early breakfast (max 1 h); reach the centre by 9:15 am (paper 10:00 am–1:00 pm)",
}

# One line per paper: what to revise in the last days (used in Final Revision / Day Before text).
FOCUS = {
    "FBLC":  "Contract Act (offer-acceptance, consideration, discharge), Sale of Goods (conditions vs warranties, unpaid seller), NI Act (dishonour of cheque) and the Business Communication formats",
    "FFCA":  "journal-to-final-accounts flow (rectification, BRS, depreciation, bills of exchange) and cost sheet / material and labour costing",
    "FBMS":  "formula sheet: ratio and percentages, interest, progressions, mean-median-mode, SD, correlation-regression, probability, index numbers",
    "FBEM":  "demand and supply, market forms, money and banking, business environment, management principles (Fayol, Maslow)",
    "BLE":   "Contract and Sale of Goods sections, Companies Act 2013 (meetings, directors, share capital), LLP and Partnership, labour-law thresholds, ethics cases",
    "FA":    "Partnership accounts (admission, retirement, dissolution), financial-statement formats, bills of exchange, Accounting Standards one-pagers",
    "DITX":  "heads-of-income computation formats, GST supply / ITC / returns, Customs valuation",
    "COSA":  "cost sheet, job / batch / process / service costing formats, CAS summary, cost ledger entries",
    "OMSM":  "LPP, transportation and assignment, PERT-CPM, quality tools, strategy models (Porter, BCG, Ansoff)",
    "CAA":   "share and debenture entries, Schedule II statements, cash-flow format, audit provisions of the Companies Act",
    "FMDA":  "ratio formulas, cost of capital, capital budgeting (NPV, IRR), working capital, leverage; data-analytics terms",
    "MA":    "ABC costing, marginal-costing decisions, transfer pricing, variance formulas, budgets, divisional ROI and RI",
    "CEL":   "Companies Act sections, IBC timelines, SEBI and FEMA key provisions, Competition Act, AML and cyber-security",
    "SFM":   "capital budgeting and risk, bond and equity valuation, portfolio and CAPM, derivatives pay-offs, forex hedging",
    "DIT":   "assessment of entities, penalties and prosecution, restructuring, transfer pricing, DTAA and GAAR",
    "SCM":   "decision-making techniques, ABM and JIT, performance evaluation, LP, transportation, PERT, simulation",
    "CMAD":  "Cost Records and Audit Rules, cost audit report format, management audit, internal and operational audit, forensic audit and AML",
    "CFR":   "key Ind AS, business combinations, consolidation, financial instruments, NBFCs, government accounting",
    "ITLP":  "GST supply, place of supply, valuation, ITC, refunds and returns; Customs valuation, duty drawback, export schemes",
    "SPMBV": "performance measures (balanced scorecard, EVA), enterprise risk management, valuation methods, M&A valuation",
    "RMBI":  "interest-rate, market, credit and liquidity risk measures, Basel framework, insurance products and risk management",
    "ENTS":  "entrepreneurial skill sets, ecosystem and funding, idea-to-action, scale-up, risk strategies, new-age business types",
}

# Badges: (label, name, description, "CODE-chapter")
BADGE = {
    "FBLC": ("Contract champion", 2, "FBLC Ch 2 – The Indian Contract Act: every unit ticked"),
    "FFCA": ("Accounts ace", 3, "FFCA Ch 3 – Preparation of Final Accounts: every unit ticked"),
    "FBMS": ("Stats star", 5, "FBMS Ch 5 – Central Tendency and Dispersion: every unit ticked"),
    "FBEM": ("Management mind", 5, "FBEM Ch 5 – Fundamentals of Management: every unit ticked"),
    "BLE":  ("Companies Act pro", 12, "BLE Ch 12 – The Companies Act, 2013: every unit ticked"),
    "FA":   ("Partnership pro", 4, "FA Ch 4 – Partnership Accounts: every unit ticked"),
    "DITX": ("GST guru", 5, "DITX Ch 5 – GST Laws: every unit ticked"),
    "COSA": ("Costing captain", 5, "COSA Ch 5 – Methods of Costing: every unit ticked"),
    "OMSM": ("Operations optimiser", 4, "OMSM Ch 4 – Operations Research and Production Planning: every unit ticked"),
    "CAA":  ("Audit ace", 7, "CAA Ch 7 – Audit Provisions of the Companies Act: every unit ticked"),
    "FMDA": ("Capital budgeter", 5, "FMDA Ch 5 – Capital Budgeting: every unit ticked"),
    "MA":   ("Variance virtuoso", 6, "MA Ch 6 – Standard Costing and Variance Analysis: every unit ticked"),
    "CEL":  ("Companies Act champ", 1, "CEL Ch 1 – The Companies Act, 2013: every unit ticked"),
    "SFM":  ("Derivatives dealer", 13, "SFM Ch 13 – Financial Derivatives: every unit ticked"),
    "DIT":  ("Transfer pricing pro", 13, "DIT Ch 13 – Transfer Pricing: every unit ticked"),
    "SCM":  ("Decision maker", 3, "SCM Ch 3 – Decision-making Techniques: every unit ticked"),
    "CMAD": ("Cost audit champ", 2, "CMAD Ch 2 – Cost Records and Audit Rules: every unit ticked"),
    "CFR":  ("Ind AS ace", 1, "CFR Ch 1 – Indian Accounting Standards: every unit ticked"),
    "ITLP": ("ITC champion", 5, "ITLP Ch 5 – Input Tax Credit: every unit ticked"),
    "SPMBV":("Valuation virtuoso", 7, "SPMBV Ch 7 – Valuation Methods: every unit ticked"),
    "RMBI": ("Risk manager", 2, "RMBI Ch 2 – Interest Rate Risk and Market Risk: every unit ticked"),
    "ENTS": ("Founder mindset", 3, "ENTS Ch 3 – Idea to Action: every unit ticked"),
}

# Study-hour tiers [weekday, Saturday, Sunday] by months-before-exam (same shapes as the CA pages)
TIERS_FND = {
    "full":    {"far": [7, 7, 3.5], "3": [9, 9, 4.5], "2": [12, 12, 6.0], "1": [12, 12, 6.0]},
    "working": {"far": [4, 4, 2.0], "3": [5, 5, 2.5], "2": [7, 7, 3.5],   "1": [9, 9, 4.5]},
}
TIERS_ADV = {
    "full":    {"far": [10, 10, 5], "3": [11, 11, 5.5], "2": [12, 12, 6], "1": [12, 12, 6]},
    "college": {"far": [4, 7, 7],   "3": [4, 7, 7],     "2": [4, 8, 8],  "1": [8, 10, 10]},
    "working": {"far": [3, 5, 8],   "3": [3, 5, 8],     "2": [3, 6, 9],  "1": [6, 8, 10]},
}
PRESETS_FND = [
    {"id": "full",    "name": "Full-time (recommended)", "desc": "The standard ArivuPro CMA Foundation plan"},
    {"id": "working", "name": "Part-time / coaching",    "desc": "Coaching or school hours; study before and after"},
]
PRESETS_ADV = [
    {"id": "full",    "name": "Full-time (recommended)", "desc": "Practical training not started, or on study leave"},
    {"id": "college", "name": "Part-time / practical training", "desc": "Office hours on weekdays, intensive on weekends"},
    {"id": "working", "name": "Working professional",    "desc": "Limited weekday hours, more on weekends"},
]

# Baseline month -> (weekday, sunday) hours for the Excel timetable (engine re-plans from the tiers)
HOURS_FND = {1: (7, 3.5), 2: (7, 3.5), 3: (9, 4.5), 4: (12, 6), 5: (12, 6), 6: (12, 6)}
HOURS_ADV = {1: (10, 5), 2: (10, 5), 3: (11, 5.5), 4: (12, 6), 5: (12, 6), 6: (12, 6)}


def _calendar(order, F, R1, R2):
    """Baseline dates counted back from the first paper. order = papers sorted by exam date."""
    n = len(order); E0 = PAPERS[order[0]][2]
    d = dt.timedelta
    final_start = E0 - d(1 + F)
    m3e = final_start - d(1); m3s = m3e - d(n - 1)
    r2e = m3s - d(1);         r2s = r2e - d(R2 - 1)
    m2e = r2s - d(1);         m2s = m2e - d(n - 1)
    r1e = m2s - d(1);         r1s = r1e - d(R1 - 1)
    m1e = r1s - d(1);         m1s = m1e - d(n - 1)
    buffer = m1s - d(1);      p1_end = buffer - d(1)
    cyc = lambda s: [(s + d(i), [p]) for i, p in enumerate(order)]
    return dict(p1_end=p1_end, buffer=buffer, mocks={1: cyc(m1s), 2: cyc(m2s), 3: cyc(m3s)},
                r1=(r1s, r1e), r2=(r2s, r2e), final_start=final_start, eve=E0 - d(1))


def _finals(order, cal, F):
    """Final-revision days (two papers a day), the day before each paper that has a free day before it."""
    n = len(order); lvl = LEVEL[order[0]]; out = {}
    pair = lambda k: (order[(2 * k) % n], order[(2 * k + 1) % n]) if n > 1 else (order[0], order[0])
    for k in range(F):
        a, b = pair(k); day = cal["final_start"] + dt.timedelta(k)
        second = k >= (n + 1) // 2
        tag = "FINAL REVISION (2nd pass: weak chapters + Error Log)" if second else "FINAL REVISION"
        out[day] = [(a, 6, f"{tag} – {SUBJECTS[a][0]}: {FOCUS[a]}; 30 MCQs timed"),
                    (b, 6, f"{tag} – {SUBJECTS[b][0]}: {FOCUS[b]}; 30 MCQs timed")]
    def day_before(p, multi=None):
        what = multi or f"{SUBJECTS[p][0]} only"
        return [(p, 9, f"DAY BEFORE {PAPERS[p][0].split(' – ')[0].upper()} – {what}: {FOCUS[p]}; 30 MCQs timed"),
                ("Rest", 3, "Stop by 8 pm. Pack admit card, ID, pens. Sleep 8 h")]
    if lvl == "fnd":
        out[cal["eve"]] = day_before(order[0], "all four papers")
        out[cal["eve"]][0] = (order[0], 9, "DAY BEFORE THE EXAM – all four papers, 2 h each: " + "; ".join(f"{SUBJECTS[p][0]} – {FOCUS[p]}" for p in order) + "; 15 MCQs per paper timed")
    else:
        out[cal["eve"]] = day_before(order[0])
        for i in range(1, n):  # a free day between two papers (single-group plans only)
            gap = PAPERS[order[i]][2] - dt.timedelta(1)
            if gap > PAPERS[order[i - 1]][2]: out[gap] = day_before(order[i])
    return out


def _plan(pid, title, short, file, papers, blocks, both, note):
    order = sorted(papers, key=lambda p: (PAPERS[p][2], papers.index(p)))
    lvl = LEVEL[order[0]]
    F, R1, R2 = (6, 10, 6) if both else (7, 11, 6)
    cal = _calendar(order, F, R1, R2)
    adv = lvl != "fnd"
    return dict(
        title=title, short=short, file=file, papers=order, blocks=blocks, level=lvl,
        hours=HOURS_ADV if adv else HOURS_FND,
        p1_end=cal["p1_end"], buffer=cal["buffer"], mocks=cal["mocks"], r1=cal["r1"], r2=cal["r2"],
        final=_finals(order, cal, F),
        bench=60, bench_label="Safe-pass zone (60+ per paper)", note=note,
        special=[(p, BADGE[p][0], BADGE[p][2], f"{p}-{BADGE[p][1]}") for p in (order[0], order[-1])],
    )


_PASS = "ICMAI pass criteria: at least 40% in every paper AND 50% aggregate"
def _plans():
    out = {}
    out["cma-foundation"] = _plan("cma-foundation", "CMA Foundation", "CMA Foundation", "CMA_Foundation_Jun2027_Timetable.xlsx",
        ["FBLC", "FFCA", "FBMS", "FBEM"], [("FBLC", "FFCA"), ("FBMS", "FBEM")], False,
        _PASS + ". All four papers are on one day, 50 MCQs each with no negative marking — this plan targets 60+ in every paper.")
    out["cma-inter-g1"] = _plan("cma-inter-g1", "CMA Inter Group I", "CMA Inter Group I", "CMA_Inter_Group1_Jun2027_Timetable.xlsx",
        ["BLE", "FA", "DITX", "COSA"], [("BLE", "FA"), ("DITX", "COSA")], False,
        _PASS + " per group. This plan targets 60+ in every paper so one weak paper cannot pull the group below 50%.")
    out["cma-inter-g2"] = _plan("cma-inter-g2", "CMA Inter Group II", "CMA Inter Group II", "CMA_Inter_Group2_Jun2027_Timetable.xlsx",
        ["OMSM", "CAA", "FMDA", "MA"], [("OMSM", "CAA"), ("FMDA", "MA")], False,
        _PASS + " per group. This plan targets 60+ in every paper.")
    out["cma-inter-both"] = _plan("cma-inter-both", "CMA Inter Both Groups", "CMA Inter Both Groups", "CMA_Inter_BothGroups_Jun2027_Timetable.xlsx",
        ["BLE", "FA", "DITX", "COSA", "OMSM", "CAA", "FMDA", "MA"],
        [("BLE", "FA"), ("DITX", "COSA"), ("OMSM", "CAA"), ("FMDA", "MA")], True,
        _PASS + " per group. Both groups run on 8 back-to-back days, so there is no free day between papers — stamina and sleep matter. This plan targets 60+ in every paper.")
    out["cma-final-g3"] = _plan("cma-final-g3", "CMA Final Group III", "CMA Final Group III", "CMA_Final_Group3_Jun2027_Timetable.xlsx",
        ["CEL", "SFM", "DIT", "SCM"], [("CEL", "SFM"), ("DIT", "SCM")], False,
        _PASS + " per group. This plan targets 60+ in every paper.")
    for key, code in (("spmbv", "SPMBV"), ("rmbi", "RMBI"), ("ents", "ENTS")):
        out[f"cma-final-g4-{key}"] = _plan(f"cma-final-g4-{key}", f"CMA Final Group IV ({code})", f"CMA Final Group IV · {code}",
            f"CMA_Final_Group4_{code}_Jun2027_Timetable.xlsx", ["CMAD", "CFR", "ITLP", code],
            [("CMAD", "CFR"), ("ITLP", code)], False,
            _PASS + f" per group. Elective chosen: {PAPERS[code][0]}. This plan targets 60+ in every paper.")
        out[f"cma-final-both-{key}"] = _plan(f"cma-final-both-{key}", f"CMA Final Both Groups ({code})", f"CMA Final Both Groups · {code}",
            f"CMA_Final_BothGroups_{code}_Jun2027_Timetable.xlsx",
            ["CEL", "SFM", "DIT", "SCM", "CMAD", "CFR", "ITLP", code],
            [("CEL", "SFM"), ("DIT", "SCM"), ("CMAD", "CFR"), ("ITLP", code)], True,
            _PASS + f" per group. Both groups run on 8 back-to-back days. Elective chosen: {PAPERS[code][0]}. This plan targets 60+ in every paper.")
    return out

PLANS = _plans()

PRIO = {"High": 1.25, "Medium": 1.0, "Low": 0.75}

# Relative first-reading effort per subject. Only the SHAPE matters (the Excel scales it to the
# days available); the in-browser engine uses the unit hours in cma_data.xlsx directly.
TARGET = {
    "FBLC": 60, "FFCA": 70, "FBMS": 65, "FBEM": 55,
    "BLE": 70, "FA": 90, "DITX": 90, "COSA": 85, "OMSM": 70, "CAA": 85, "FMDA": 90, "MA": 85,
    "CEL": 90, "SFM": 100, "DIT": 100, "SCM": 90, "CMAD": 80, "CFR": 100, "ITLP": 85,
    "SPMBV": 80, "RMBI": 80, "ENTS": 70,
}
RAW = {
    s: sum(h * PRIO[IMP[s][no][1]] for no, _, us in CH[s] for _, h in us)
    for s in CH
}
SW = {s: TARGET[s] / RAW[s] for s in CH}

def q(x): return round(x * 4) / 4


# ──────────────────────────────────────────────────────────────────────────────
# Core build — identical structure to gen_inter.py build()
# ──────────────────────────────────────────────────────────────────────────────
def build(pid):
    C    = PLANS[pid]
    subs = C["papers"]                          # 1 subject per paper for CS
    START = D(2027, 1, 1)
    EXG = {}                                   # exam date -> papers on that date (Foundation: all four)
    for p in C["papers"]: EXG.setdefault(PAPERS[p][2], []).append(p)
    EXAMS = {d: ps[0] for d, ps in EXG.items()}
    LV = C["level"]; PT = PAPER_TIME[LV]; EH = DUR[LV]   # exam hours per paper
    END   = max(EXAMS)
    MOCKDAY = {d: (n, ps) for n, lst in C["mocks"].items() for d, ps in lst}
    FINAL   = C["final"]

    def phase_of(d):
        if d <= C["p1_end"]:             return "Phase 1 – Study (SM + PYQ)"
        if d == C["buffer"]:             return "Buffer / Prep for Mock 1"
        if d in MOCKDAY:                 return f"Mock Exam {MOCKDAY[d][0]}"
        if C["r1"][0] <= d <= C["r1"][1]: return "Revision 1"
        if C["r2"][0] <= d <= C["r2"][1]: return "Revision 2"
        if d in EXAMS:                   return "EXAM DAY"
        return "Final Revision"

    def planned(d):
        wk, sun = C["hours"][d.month]
        if d in MOCKDAY or d in FINAL: return wk
        return sun if d.weekday() == 6 else wk

    def recap_h(d):
        if d in EXAMS:          return 0
        if d.weekday() == 6:    return 0.5
        return 0.5 if d.month in (1, 2) else 0.75

    def wf(s, no): return PRIO[IMP[s][no][1]] * SW[s]

    def units(phase):
        out = {}
        for s in subs:
            chs = CH[s]
            if phase == "R2":
                chs = sorted(chs, key=lambda c: {"High": 0, "Medium": 1, "Low": 2}[IMP[s][c[0]][1]])
            lst = []
            for no, name, us in chs:
                tot = sum(h for _, h in us) * wf(s, no)
                key = f"{s} Ch {no}:"
                nm  = f"{name} [{IMP[s][no][1].upper()}]"
                if phase == 1:
                    for u, h in us:
                        lst.append({"label": f"{key} {nm} — {u}", "hours": h * wf(s, no), "key": key})
                elif phase == "R1":
                    lst.append({"label": f"{key} {nm} — REVISION 1: re-read concept notes, re-solve ICMAI study material illustrations, PYQs (last 4 attempts), RTP; 10 MCQs", "hours": max(1, round(tot * .42 * 2) / 2), "key": key})
                else:
                    lst.append({"label": f"{key} {nm} — REVISION 2: one-page summary/law provision sheet, MTP questions, timed MCQ drill, weak-area fix", "hours": max(1, round(tot * .30 * 2) / 2), "key": key})
            out[s] = lst
        return out

    def alloc_block(U, days, a, b):
        # if both subjects are the same (solo paper), assign all hours to it
        solo = (a == b)
        avail = sum(h for _, h in days)
        need  = sum(u["hours"] for s in ({a} if solo else (a, b)) for u in U[s])
        sc    = avail * .965 / need if need else 1
        for s in ({a} if solo else (a, b)):
            for u in U[s]:
                u["rem"] = max(.25, q(u["hours"] * sc)); u["full"] = u["rem"]
        ptr = {a: 0} if solo else {a: 0, b: 0}
        rem = {s: sum(u["rem"] for u in U[s]) for s in ptr}
        plan, lastd = {}, {}
        for i, (d, hrs) in enumerate(days):
            left = len(days) - i
            if solo:
                ss = []
                tx, ks, lf = [], [], hrs
                while lf > .01 and ptr[a] < len(U[a]):
                    u = U[a][ptr[a]]; take = min(u["rem"], lf)
                    u["rem"] -= take; lf -= take; rem[a] -= take
                    tag = ""
                    if u["rem"] > .01:   tag = " (start)" if abs(take + u["rem"] - u["full"]) < .01 else " (contd.)"
                    elif abs(take - u["full"]) > .01: tag = " (finish)"
                    tx.append(f"{u['label']}{tag} [{take:g}h]"); ks.append(u["key"])
                    if u["rem"] <= .01: ptr[a] += 1
                if lf > .01: tx.append(f"{a}: buffer – Error-Log review / MCQ drill / pending topics [{lf:g}h]")
                ss.append([a, hrs, tx, ks]); lastd[a] = d
                # pad second slot with rest
                ss.append(["Rest", 0, ["(continue above or rest)"], []])
                plan[d] = ss
            else:
                fa, fb = rem[a] / left, rem[b] / left
                split  = q(hrs * fa / (fa + fb)) if fa + fb > 0 else hrs / 2
                split  = min(max(split, .5), hrs - .5)
                ss = []
                for s, h in ((a, split), (b, hrs - split)):
                    tx, ks, lf = [], [], h
                    while lf > .01 and ptr[s] < len(U[s]):
                        u = U[s][ptr[s]]; take = min(u["rem"], lf)
                        u["rem"] -= take; lf -= take; rem[s] -= take
                        tag = ""
                        if u["rem"] > .01:   tag = " (start)" if abs(take + u["rem"] - u["full"]) < .01 else " (contd.)"
                        elif abs(take - u["full"]) > .01: tag = " (finish)"
                        tx.append(f"{u['label']}{tag} [{take:g}h]"); ks.append(u["key"])
                        if u["rem"] <= .01: ptr[s] += 1
                    if lf > .01: tx.append(f"{s}: buffer – Error-Log review / MCQ drill / pending topics [{lf:g}h]")
                    ss.append([s, h, tx, ks]); lastd[s] = d
                plan[d] = ss
        # carry-overs (only subjects that actually have a lastd entry)
        for s in list(ptr):
            if s not in lastd: continue
            while ptr[s] < len(U[s]):
                u = U[s][ptr[s]]
                for x in plan[lastd[s]]:
                    if x[0] == s:
                        x[2].append(f"{u['label']} (carry-over – use buffer time) [{u['rem']:g}h]")
                        x[3].append(u["key"])
                ptr[s] += 1
        return {d: [(s, h, "\n".join(t), k) for s, h, t, k in ss] for d, ss in plan.items()}

    def allocate(U, days):
        def blk_subs(blk): return [blk[0]] if blk[0] == blk[1] else list(blk)
        need  = [sum(u["hours"] for s in blk_subs(blk) for u in U[s]) for blk in C["blocks"]]
        tot   = sum(h for _, h in days)
        plan  = {}; start = 0; cum = 0; target = 0
        for bi, blk in enumerate(C["blocks"]):
            target += tot * need[bi] / sum(need)
            if bi == len(C["blocks"]) - 1:
                end = len(days)
            else:
                end = start
                while end < len(days) and cum + days[end][1] <= target + days[end][1] / 2:
                    cum += days[end][1]; end += 1
                end = max(end, start + 1)
            plan.update(alloc_block(U, days[start:end], *blk)); start = end
        return plan

    def sdays(a, b):
        return [(d, planned(d) - recap_h(d)) for d in dr(a, b)
                if d.weekday() != 6 and d not in MOCKDAY]

    plan1  = allocate(units(1),    sdays(START, C["p1_end"]))
    planr1 = allocate(units("R1"), sdays(*C["r1"]))
    planr2 = allocate(units("R2"), sdays(*C["r2"]))

    def week_keys(plan, sun):
        seen = []
        for k in range(6, 0, -1):
            for s, h, t, ks in plan.get(sun - dt.timedelta(k), []):
                for x in ks:
                    if x not in seen: seen.append(x)
        return seen

    SR = "\n↳ Last 15 min = SESSION RECAP: close the material, write this session's key provisions / case principles / formulas on the chapter's one-page summary sheet + 5 flashcards"

    rows = []
    mock_src = {1: "ICMAI MTP Series 1 (or an ArivuPro full-syllabus test)", 2: "ICMAI MTP Series 2", 3: "Latest ICMAI question paper / RTP-based full test"}

    for d in dr(START, END):
        hrs = planned(d); ph = phase_of(d); rh = recap_h(d); keys = []
        s1 = s2 = ("", 0, "")
        src = plan1 if d in plan1 else planr1 if d in planr1 else planr2 if d in planr2 else None
        if src:
            ss = src[d]
            s1 = (ss[0][0], ss[0][1], ss[0][2] + SR); keys += ss[0][3]
            s2 = (ss[1][0], ss[1][1], ss[1][2] + SR); keys += ss[1][3]
        elif d.weekday() == 6 and d not in MOCKDAY and d not in EXAMS and d not in FINAL and d != C["buffer"]:
            pl  = plan1 if d <= C["p1_end"] else planr1 if d <= C["r1"][1] else planr2
            ks  = week_keys(pl, d); kt = ", ".join(ks).replace(":", "") or "chapters of this week"
            th  = round((hrs - rh) * .5 * 2) / 2
            if d <= C["p1_end"]:
                s1 = ("Test",   th,          f"WEEKLY TEST (timed, closed book): {kt}\nICMAI pattern: 30 MCQs + descriptive/numerical questions from this week's chapters")
                s2 = ("Review", hrs - rh - th, "Self-evaluate against ICMAI suggested answers → Error Log → clear the week's backlog\nWEEKLY RECAP (last 45 min): read the one-page summary of EVERY chapter covered Mon–Sat; re-solve Error Log items; 15 min plan for next week")
            else:
                s1 = ("Test",   th,          f"WEEKLY REVISION TEST (timed): {kt}\nUse ICMAI RTP / MTP questions of these chapters")
                s2 = ("Review", hrs - rh - th, "Evaluate → update Error Log & summary sheets → close pending revision items\nWEEKLY RECAP (last 45 min): summaries of every chapter revised Mon–Sat; re-solve Error Log items; 15 min plan")
        elif d == C["buffer"]:
            s1 = ("All",  2, "Prepare for Mock 1: section lists, formula sheets for every paper — open-book-free recall")
            s2 = ("Rest", hrs - rh - 2, "Light skim of Error Log; sleep early. Mock 1 starts tomorrow.")
        elif d in MOCKDAY:
            n, ps = MOCKDAY[d]
            if len(ps) == 1:
                p = ps[0]
                s1 = (p, EH + 2, f"MOCK {n} – {PAPERS[p][0]} ({PT}; real slot {SLOT[LV]})\nSit at exam conditions. Source: {mock_src[n]}\nThen 2 h: mark strictly against ICMAI answers, fill Mock Tracker, log every lost mark in Error Log")
                lst = C["mocks"][n]; idx = [x[0] for x in lst].index(d)
                if idx < len(lst) - 1:
                    nx = lst[idx + 1][1][0]
                    s2 = (nx, hrs - rh - EH - 2, f"Morning: revise {PAPERS[nx][0]} for tomorrow's mock (summary sheets + Error Log)")
                else:
                    s2 = ("All", hrs - rh - EH - 2, f"Morning: fix the weakest 3 topics found across Mock {n} – re-solve, re-read")
            else:
                a, b = ps[0], ps[1]
                h1 = round((hrs - rh) / 2 * 4) / 4
                s1 = (a, h1,          f"MOCK {n} (morning, 9 am) – {PAPERS[a][0]}\nSource: {mock_src[n]}. Evaluate tonight: 1.5 h")
                s2 = (b, hrs - rh - h1, f"MOCK {n} (afternoon) – {PAPERS[b][0]}\nEvaluate tonight: 1.5 h; log every lost mark in Error Log")
        elif d in FINAL:
            a, b = FINAL[d]
            s1 = a; s2 = (b[0], b[1] - rh, b[2]); hrs = s1[1] + s2[1] + rh
        elif d in EXAMS:
            g = EXG[d]
            if len(g) == 1:
                p = g[0]
                s1 = (p, 3, f"EXAM – {PAPERS[p][0]} ({PT}, {SLOT[LV]}). {EXAM_PRE[LV]}")
                s2 = ("Rest", 0, "No study after the paper. Do not discuss answers."); hrs = 3
            else:   # Foundation: all papers on one day, two per session
                a, b = g[:2], g[2:]
                nm = lambda ps: " + ".join(PAPERS[x][0].split(" – ")[0] + " " + x for x in ps)
                s1 = (a[0], EH * len(a), f"EXAM – {nm(a)} (10:00 am–12:00 noon). {EXAM_PRE[LV]}")
                s2 = (b[0], EH * len(b), f"EXAM – {nm(b)} (2:00–4:00 pm). Short lunch break; do not discuss the morning papers."); hrs = EH * len(g)
        rows.append({"date": d, "phase": ph, "hours": hrs, "s1": s1, "s2": s2, "keys": keys, "recap_h": rh})

    CHNAME = {f"{s} Ch {no}:": f"{s} Ch {no} {name}" for s in subs for no, name, _ in CH[s]}
    for i, r in enumerate(rows):
        if r["recap_h"] == 0: r["recap"] = "— (exam day: morning skim only)"; continue
        if i == 0: r["recap"] = "First day – no recap. Use 30 min to set up: Error Log notebook, one-page summary-sheet folder (one page per chapter), flashcard box"; continue
        pv = rows[i - 1]; pk = []
        for k in pv["keys"]:
            if k not in pk: pk.append(k)
        if pk: r["recap"] = "MORNING RECAP (active recall, closed book) of yesterday: " + "; ".join(CHNAME.get(k, k) for k in pk) + " → write key provisions/cases/formulas from memory, then check against summary sheet; re-do 2 flashcards you got wrong"
        elif pv["phase"].startswith("Mock"): r["recap"] = "MORNING RECAP: re-read yesterday's mock Error Log entries; 15 min summary sheet of TODAY's paper"
        elif pv["s1"][0] == "Test": r["recap"] = "MORNING RECAP: Sunday test corrections + last week's Error Log items (closed book, then check)"
        elif pv["phase"] == "EXAM DAY": r["recap"] = "MORNING RECAP: nothing from yesterday's exam – 30 min summary sheets of today's subject only"
        else: r["recap"] = "MORNING RECAP: yesterday's summary sheets + Error Log (closed book, then check)"

    return C, subs, rows, EXAMS



# ──────────────────────────────────────────────────────────────────────────────
# Excel workbook (same structure as gen_inter.py workbook())
# ──────────────────────────────────────────────────────────────────────────────
def F(bold=False, size=10, color="000000", italic=False):
    return Font(name="Arial", bold=bold, size=size, color=color, italic=italic)

thin   = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR    = PatternFill("solid", fgColor="1F4E3D")
SUBF   = PatternFill("solid", fgColor="D9EAD3")
INP    = PatternFill("solid", fgColor="FFFF00")
WRAP   = Alignment(wrap_text=True, vertical="top")
CEN    = Alignment(horizontal="center", vertical="center", wrap_text=True)

def hdr(ws, r, hs):
    for c, h in enumerate(hs, 1):
        x = ws.cell(row=r, column=c, value=h)
        x.font = F(True, 10, "FFFFFF"); x.fill = HDR; x.alignment = CEN; x.border = BORDER

def colL(n):
    s = ""
    while n: n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s




# ──────────────────────────────────────────────────────────────────────────────
# Exam-strategy text (Excel "Exam Strategy" sheet): (pattern, time plan, where marks are won, where marks are lost)
# ──────────────────────────────────────────────────────────────────────────────
_TIME = {
    "fnd":   "1 h per paper ≈ 72 sec per MCQ. Pass 1: answer every sure MCQ (35 min). Pass 2: the doubtful ones (20 min). Last 5 min: fill every blank — there is no negative marking.",
    "law":   "MCQs first (35–40 min). Then 5 of 7 descriptive questions in 20 min each, 4 steps: Provision → Facts → Apply → Conclusion. Keep 10 min to re-read.",
    "num":   "MCQs first (30–35 min). Pick the 5 numericals you are surest of; do the long one first while fresh (30 min), 20 min each for the rest, show working notes.",
    "mix":   "MCQs first (35 min). Then split the descriptive time by section weight; attempt the section you are stronger in first, working notes and formulas stated.",
}
_WON = {
    "FBLC": "Contract Act and Sale of Goods carry most of Section A; Business Communication is 15–20 easy marks.",
    "FFCA": "Accounting entries and final accounts are mechanical once the format is fixed; cost-sheet questions are formula-driven.",
    "FBMS": "Formula recall and speed. Statistics (60%) is more scoring than Mathematics for most students.",
    "FBEM": "Definitions and distinctions in Economics; management principles are direct recall.",
    "BLE":  "Companies Act (40%) and Contract Act are the bulk; ethics case studies reward structured, principle-based answers.",
    "FA":   "Partnership accounts and financial-statement formats; Accounting Standards give theory marks with little effort.",
    "DITX": "Direct and indirect tax are 50/50 — GST (supply, ITC, returns) is the most predictable block; give a full computation layout.",
    "COSA": "Methods of Costing and Cost Accounting Techniques are 60% of the paper; format-driven answers score full marks.",
    "OMSM": "Operations Research (LPP, transportation, assignment) and PERT/CPM are formula-driven; strategy models score on correct application.",
    "CAA":  "Corporate accounting entries and Schedule II formats; Audit provisions (Companies Act) are section-driven.",
    "FMDA": "Capital budgeting, cost of capital and working-capital numericals; data-analytics section is short and conceptual.",
    "MA":   "Variance analysis, budgeting and decision-making tools are numerical and predictable.",
    "CEL":  "Companies Act is 40% of the paper; quote section numbers and timelines exactly. IBC and SEBI add precision marks.",
    "SFM":  "Portfolio, valuation and derivatives numericals; clean formula layouts and stated assumptions earn step marks.",
    "DIT":  "Assessment of entities and tax management are predictable; transfer pricing and DTAA are numerical scoring areas.",
    "SCM":  "Decision-making and performance-evaluation numericals plus the quantitative techniques (LP, transportation, PERT) are mechanical.",
    "CMAD": "Cost audit (50%) is rule- and format-driven: Cost Records and Audit Rules, CAS, the cost audit report. Management audit is structured theory.",
    "CFR":  "Ind AS application, business combinations and consolidation are numerical and format-driven.",
    "ITLP": "GST (70%): supply, place of supply, valuation and ITC give most marks; Customs valuation and export schemes add predictable theory.",
    "SPMBV": "Performance-measurement numericals and valuation methods (DCF, relative valuation) are formula-driven.",
    "RMBI": "Risk measures and Basel/insurance concepts; numerical questions on interest-rate and credit risk are formula-driven.",
    "ENTS": "Case-based answers on ecosystem, funding and scale-up; structured frameworks score well.",
}
_LOST = {
    "FBLC": "Mixing offer/acceptance with consideration rules; skipping Business Communication as 'easy'.",
    "FFCA": "Missed adjustments in final accounts; wrong cost-sheet headings; not attempting the Cost Accounting half.",
    "FBMS": "Formula slips under time pressure; skipping Calculus and Probability as 'hard'.",
    "FBEM": "Confusing market forms; leaving Management for the last day.",
    "BLE":  "Generic answers with no section number; ignoring the small Industrial Laws (about 15%) — easy marks.",
    "FA":   "Partnership goodwill and revaluation entries; format errors in financial statements.",
    "DITX": "Skipping Customs or Basics as 'small'; GST answers without the supply type and rate; no computation layout.",
    "COSA": "Wrong format for process-costing and contract-costing; ignoring CAS theory.",
    "OMSM": "LPP set-up errors; PERT critical-path mistakes; treating Strategic Management as 'common sense'.",
    "CAA":  "Audit answers without the section number; Schedule II presentation errors.",
    "FMDA": "Formula mix-ups in cost of capital; skipping Business Data Analytics as 'extra'.",
    "MA":   "Variance sign and formula errors; no conclusion on decision-making questions.",
    "CEL":  "Section numbers and timelines wrong; confusing Competition, FEMA and SEBI provisions; skipping the smaller Economic Laws.",
    "SFM":  "Derivatives pay-off errors; forgetting assumptions in portfolio numericals.",
    "DIT":  "Treating International Taxation as optional; transfer-pricing method selection without reason.",
    "SCM":  "Unfinished LP/transportation tables; ignoring performance-evaluation theory.",
    "CMAD": "Skipping Management Audit and Forensic Audit as 'theory' — they are 35% of the paper.",
    "CFR":  "Consolidation adjustment errors; incorrect Ind AS recognition criteria.",
    "ITLP": "Place-of-supply and ITC-blocked-credit mistakes; neglecting Customs (30%).",
    "SPMBV": "Wrong valuation method for the facts; skipping Enterprise Risk Management theory.",
    "RMBI": "Mixing risk types; skipping the Insurance half (40%).",
    "ENTS": "Generic answers without a framework; ignoring the smaller modules (10% each).",
}
_KIND = {  # which time plan fits
    "FBLC": "fnd", "FFCA": "fnd", "FBMS": "fnd", "FBEM": "fnd",
    "BLE": "law", "CEL": "law", "ENTS": "law",
    "FA": "num", "COSA": "num", "MA": "num", "SFM": "num", "SCM": "num", "CFR": "num", "FMDA": "num",
    "DITX": "mix", "OMSM": "mix", "CAA": "mix", "DIT": "mix", "CMAD": "mix", "ITLP": "mix", "SPMBV": "mix", "RMBI": "mix",
}

def _pattern(p):
    lv = LEVEL[p]
    if lv == "fnd":
        return f"50 MCQs x 2 marks = 100 marks, 1 h, offline OMR, no negative marking. {SECTIONS[p]}."
    return f"3 h, 100 marks: 30 MCQs + 70 marks descriptive (any 5 of 7 questions). {SECTIONS[p].strip()}"

STRAT = {p: (_pattern(p), _TIME[_KIND[p]], _WON[p], _LOST[p]) for p in LEVEL}


def workbook(pid, C, subs, rows, EXAMS):
    wb   = Workbook()
    SF   = {s: PatternFill("solid", fgColor=SUBJECTS[s][3]) for s in SUBJECTS}
    FC   = {s: SUBJECTS[s][2] for s in SUBJECTS}
    OTH  = {"Test": "FFF2CC", "Review": "FFF2CC", "Rest": "EDEDED", "All": "FFF2CC"}
    PHF  = {"Mock Exam 1": "F8CBAD", "Mock Exam 2": "F8CBAD", "Mock Exam 3": "F8CBAD",
            "EXAM DAY": "FF9999", "Revision 1": "C6E0B4", "Revision 2": "A9D08E", "Final Revision": "FFD966"}
    ex_dates = sorted(EXAMS)

    # Dashboard
    ws = wb.active; ws.title = "Dashboard"
    ws["A1"] = f"{C['title']} – June 2027 | Day-wise Study Timetable (Jan 2027 – Jun 2027)"
    ws["A1"].font = F(True, 14, "1F4E3D")
    ws["A2"] = "ArivuPro Academy | ICMAI Syllabus 2022 | June 2027 dates are TENTATIVE — verify at icmai.in"
    ws["A2"].font = F(italic=True, color="595959")

    blocks_txt = ", then ".join(" + ".join(SUBJECTS[s][0] for s in b if s in SUBJECTS) for b in C["blocks"])
    m  = C["mocks"]; fr = lambda lst: f"{lst[0][0].strftime('%d %b')} – {lst[-1][0].strftime('%d %b')}"
    guide = [
        f"1. 'Daily Timetable' is the master sheet: every date from 1-Jan-2027 to {ex_dates[-1].strftime('%d-%b-%Y')} shows exactly 2 subjects, the chapter/unit to study and the hours for each. Subjects are taken TWO AT A TIME: {blocks_txt} — in Phase 1 and again in revision. HIGH-priority chapters get 25% more time, LOW-priority 25% less.",
        "2. Each evening mark 'Done?' (Y/N) and enter 'Actual Hrs'. Dashboard and Chapter Master update automatically.",
        "3. Recap system: MORNING RECAP (first 30–45 min, closed-book recall of yesterday), SESSION RECAP (last 15 min of each session — summary sheet + flashcards), WEEKLY RECAP (Sunday, after the weekly test).",
        f"4. Three full mock cycles: Mock 1 ({fr(m[1])}), Mock 2 ({fr(m[2])}), Mock 3 ({fr(m[3])}). Enter scores in 'Mock & Test Tracker'.",
        f"5. Revision 1 ({C['r1'][0].strftime('%d %b')} – {C['r1'][1].strftime('%d %b')}, ~42% of study time per chapter) and Revision 2 ({C['r2'][0].strftime('%d %b')} – {C['r2'][1].strftime('%d %b')}, ~30%, HIGH chapters first). The day before each paper is for that paper only.",
        "6. " + C["note"],
        "7. Yellow cells are for the student to fill in. Everything else is calculated.",
        "8. IMPORTANT: If ICMAI changes the exam dates, update the exam dates in cma_data.xlsx (Papers sheet) and re-run python cma_build.py — the entire timetable regenerates automatically.",
    ]
    for i, g in enumerate(guide):
        c = ws.cell(row=4 + i, column=1, value=g)
        c.font = F(); c.alignment = WRAP
        ws.merge_cells(start_row=4 + i, start_column=1, end_row=4 + i, end_column=10)
        ws.row_dimensions[4 + i].height = 42
    r = 13
    ws.cell(row=r, column=1, value="KEY INPUTS").font = F(True, 11); r += 1
    hdr(ws, r, ["Item", "Value", "Note"])
    inp = [(f"Exam date – {PAPERS[p][0]}", PAPERS[p][2], "TENTATIVE — verify at icmai.in; update xlsx and rebuild if changed") for p in C["papers"]]
    hh  = C["hours"]
    inp += [
        ("Study hours – Jan–Feb (Mon–Sat / Sun)",  f"{hh[1][0]} / {hh[1][1]}",  "Sunday = weekly test + review + recap"),
        ("Study hours – Mar–Apr (Mon–Sat / Sun)",  f"{hh[3][0]} / {hh[3][1]}",  ""),
        ("Study hours – May–Jun (Mon–Sat / Sun)",  f"{hh[5][0]} / {hh[5][1]}",  "Mock and final-revision days run at full hours"),
        ("Starting point",  "ICMAI study material; self-study from Module 1", "ArivuPro assumption"),
        ("Source material", "ICMAI Study Material, PYQs (last 4 attempts), RTP, MTP",       "icmai.in / student portal"),
    ]
    for i, (a, b, cc) in enumerate(inp):
        rr = r + 1 + i
        ws.cell(row=rr, column=1, value=a)
        cb = ws.cell(row=rr, column=2, value=b); cb.font = F(color="0000FF"); cb.fill = INP
        if isinstance(b, dt.date): cb.number_format = "DD-MMM-YYYY"
        ws.cell(row=rr, column=3, value=cc).font = F(italic=True, color="595959")
        for c in range(1, 4): ws.cell(row=rr, column=c).border = BORDER; ws.cell(row=rr, column=c).alignment = WRAP
        ws.cell(row=rr, column=1).font = F()
    r = r + len(inp) + 2

    # Phase summary
    ws.cell(row=r, column=1, value="PHASE SUMMARY").font = F(True, 11); r += 1
    hdr(ws, r, ["Phase", "Days", "Planned Hours", "Actual Hours", "Days Done", "% Days Done"])
    phs = []
    for x in rows:
        if x["phase"] not in phs: phs.append(x["phase"])
    f0 = r + 1
    for i, ph in enumerate(phs):
        rr = r + 1 + i
        ws.cell(row=rr, column=1, value=ph)
        ws.cell(row=rr, column=2, value=f"=COUNTIF('Daily Timetable'!$D:$D,A{rr})")
        ws.cell(row=rr, column=3, value=f"=SUMIF('Daily Timetable'!$D:$D,A{rr},'Daily Timetable'!$E:$E)")
        ws.cell(row=rr, column=4, value=f"=SUMIF('Daily Timetable'!$D:$D,A{rr},'Daily Timetable'!$O:$O)")
        ws.cell(row=rr, column=5, value=f"=COUNTIFS('Daily Timetable'!$D:$D,A{rr},'Daily Timetable'!$N:$N,\"Y\")")
        ws.cell(row=rr, column=6, value=f"=IF(B{rr}=0,0,E{rr}/B{rr})").number_format = "0%"
        for c in range(1, 7): ws.cell(row=rr, column=c).font = F(); ws.cell(row=rr, column=c).border = BORDER
    rr = r + len(phs) + 1
    ws.cell(row=rr, column=1, value="TOTAL").font = F(True)
    for col in "BCDE": ws[f"{col}{rr}"] = f"=SUM({col}{f0}:{col}{rr-1})"; ws[f"{col}{rr}"].font = F(True); ws[f"{col}{rr}"].border = BORDER
    ws[f"F{rr}"] = f"=IF(B{rr}=0,0,E{rr}/B{rr})"; ws[f"F{rr}"].number_format = "0%"; ws[f"F{rr}"].border = BORDER
    ws.column_dimensions["A"].width = 46; ws.column_dimensions["B"].width = 30; ws.column_dimensions["C"].width = 40
    for j in range(4, 12): ws.column_dimensions[colL(j)].width = 12

    # Daily timetable
    wt = wb.create_sheet("Daily Timetable")
    wt["A1"] = "DAILY TIMETABLE – 2 subjects per day | Morning recap → Session 1 (+recap) → Session 2 (+recap) | Sunday = weekly test + recap | Yellow = fill daily"
    wt["A1"].font = F(True, 12, "1F4E3D")
    hdr(wt, 2, ["Date", "Day", "Month", "Phase", "Planned Hrs", "Recap Hrs", "Morning Recap – yesterday's topics", "Session 1 – Subject", "S1 Hrs", "Session 1 – What to study + session recap", "Session 2 – Subject", "S2 Hrs", "Session 2 – What to study + session recap", "Done? (Y/N)", "Actual Hrs", "Notes / Error log pointer"])
    dv = DataValidation(type="list", formula1='"Y,N"', allow_blank=True)
    wt.add_data_validation(dv)
    first = 3
    for i, x in enumerate(rows):
        rr = first + i; d = x["date"]; s1, s2 = x["s1"], x["s2"]
        vals = [d, d.strftime("%a"), d.strftime("%b-%Y"), x["phase"], x["hours"], x["recap_h"], x["recap"],
                s1[0], s1[1], s1[2], s2[0], s2[1], s2[2]]
        for cc, v in enumerate(vals, 1): wt.cell(row=rr, column=cc, value=v)
        wt.cell(row=rr, column=1).number_format = "DD-MMM-YY"
        for cc in range(1, 17):
            c = wt.cell(row=rr, column=cc); c.font = F(size=9); c.border = BORDER; c.alignment = WRAP
        for cc in (1, 2, 3, 5, 6, 9, 12, 14, 15):
            wt.cell(row=rr, column=cc).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        for cc in (6, 7): wt.cell(row=rr, column=cc).fill = PatternFill("solid", fgColor="F2F2F2")
        for sc, tc in ((8, 10), (11, 13)):
            s = wt.cell(row=rr, column=sc).value
            fl = SF.get(s) or (PatternFill("solid", fgColor=OTH[s]) if s in OTH else None)
            if fl: wt.cell(row=rr, column=sc).fill = fl; wt.cell(row=rr, column=tc).fill = fl
            if s in FC: wt.cell(row=rr, column=sc).font = F(True, 9, FC[s])
        if x["phase"] in PHF: wt.cell(row=rr, column=4).fill = PatternFill("solid", fgColor=PHF[x["phase"]])
        if d.weekday() == 6: wt.cell(row=rr, column=2).fill = PatternFill("solid", fgColor="FFF2CC")
        for cc in (14, 15, 16): wt.cell(row=rr, column=cc).fill = INP
        dv.add(wt.cell(row=rr, column=14))
        est = max(len(str(s1[2])), len(str(s2[2]))) / 70 + max(str(s1[2]).count("\n"), str(s2[2]).count("\n")) + 1
        wt.row_dimensions[rr].height = max(45, min(160, 13 * est))
    last = first + len(rows) - 1
    wt.conditional_formatting.add(f"A{first}:A{last}", FormulaRule(formula=[f'$N{first}="Y"'], fill=PatternFill("solid", fgColor="92D050")))
    wt.freeze_panes = "E3"; wt.auto_filter.ref = f"A2:P{last}"
    for col, w in zip("ABCDEFGHIJKLMNOP", [10, 5, 9, 20, 7, 6, 34, 9, 6, 60, 9, 6, 60, 7, 7, 22]):
        wt.column_dimensions[col].width = w
    leg = "Legend: " + " | ".join(f"{s} = {SUBJECTS[s][1]}" for s in subs if s in SUBJECTS) + " | PYQ = ICMAI past-year questions; RTP/MTP = ICMAI Revision Test Paper / Mock Test Paper."
    wt.cell(row=last + 2, column=1, value=leg).font = F(italic=True, size=9)
    wt.merge_cells(start_row=last + 2, start_column=1, end_row=last + 2, end_column=16)
    wt.row_dimensions[last + 2].height = 45

    # Chapter master
    wc = wb.create_sheet("Chapter Master")
    wc["A1"] = "CHAPTER MASTER – syllabus coverage, hours and progress"; wc["A1"].font = F(True, 12, "1F4E3D")
    hdr(wc, 2, ["Paper / section", "Ch", "Chapter", "Units / sub-topics", "Approx marks", "Exam priority", "Study hrs (planned)", "Rev 1 hrs", "Rev 2 hrs", "Days scheduled", "Study first date", "Study last date", "Rev 1 date", "Rev 2 date", "Self-rating after Rev 2 (1–5)", "Weak? (auto)"])
    rr = 3
    for s in subs:
        for no, name, us in CH[s]:
            key = f"{s} Ch {no}:"
            vals = [SUBJECTS[s][1], no, name,
                    "; ".join(u for u, _ in us if not u.startswith("PYQ")),
                    IMP[s][no][0], IMP[s][no][1],
                    round(sum(h for _, h in us) * PRIO[IMP[s][no][1]] * SW[s] * 2) / 2]
            for cc, v in enumerate(vals, 1): wc.cell(row=rr, column=cc, value=v)
            wc.cell(row=rr, column=6).fill = PatternFill("solid", fgColor={"High": "F4B084", "Medium": "FFE699", "Low": "E2EFDA"}[IMP[s][no][1]])
            wc.cell(row=rr, column=8, value=f"=ROUND(G{rr}*0.42*2,0)/2")
            wc.cell(row=rr, column=9, value=f"=ROUND(G{rr}*0.3*2,0)/2")
            pat = f'"*{key}*"'
            wc.cell(row=rr, column=10, value=f"=COUNTIF('Daily Timetable'!$J:$J,{pat})+COUNTIF('Daily Timetable'!$M:$M,{pat})")
            A = f"'Daily Timetable'!$A${first}:$A${last}"; PH = f"'Daily Timetable'!$D${first}:$D${last}"
            cond = f"(ISNUMBER(SEARCH(\"{key}\",'Daily Timetable'!$J${first}:$J${last}))+ISNUMBER(SEARCH(\"{key}\",'Daily Timetable'!$M${first}:$M${last}))>0)"
            mn = f'SUMPRODUCT(MIN({A}+({cond}*({PH}="Phase 1 – Study (SM + PYQ)")=0)*100000))'
            wc.cell(row=rr, column=11, value=f'=IF({mn}>100000,"",{mn})').number_format = "DD-MMM"
            for col, phn in ((12, "Phase 1 – Study (SM + PYQ)"), (13, "Revision 1"), (14, "Revision 2")):
                wc.cell(row=rr, column=col, value=f'=IFERROR(1/(1/SUMPRODUCT(MAX({A}*{cond}*({PH}="{phn}")))),"")').number_format = "DD-MMM"
            wc.cell(row=rr, column=15).fill = INP
            wc.cell(row=rr, column=16, value=f'=IF(O{rr}="","",IF(O{rr}<=2,"WEAK – add to Final Revision",""))')
            for cc in range(1, 17):
                c = wc.cell(row=rr, column=cc); c.font = F(size=9); c.border = BORDER; c.alignment = WRAP
                if cc in (1, 3): c.fill = SF.get(s, SUBF)
            rr += 1
    wc.cell(row=rr, column=3, value="TOTAL").font = F(True)
    for col in "GHIJ": wc[f"{col}{rr}"] = f"=SUM({col}3:{col}{rr-1})"; wc[f"{col}{rr}"].font = F(True)
    dv2 = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True)
    wc.add_data_validation(dv2); dv2.add(f"O3:O{rr-1}")
    wc.cell(row=rr + 2, column=1, value="Module grouping follows the ICMAI Syllabus 2022 and study material. Weights marked ~ and all hours are ArivuPro estimates. 'Approx marks' and hours are ArivuPro planning estimates; priority factor High ×1.25, Medium ×1.0, Low ×0.75. To update syllabus: edit cma_data.xlsx and run python cma_build.py.").font = F(italic=True, size=9)
    wc.merge_cells(start_row=rr + 2, start_column=1, end_row=rr + 2, end_column=16); wc.row_dimensions[rr + 2].height = 30
    wc.freeze_panes = "D3"
    for col, w in zip("ABCDEFGHIJKLMNOP", [30, 5, 38, 56, 11, 10, 9, 8, 8, 9, 10, 10, 10, 10, 12, 22]):
        wc.column_dimensions[col].width = w

    # Mock tracker
    wm = wb.create_sheet("Mock & Test Tracker")
    wm["A1"] = "MOCK EXAMS & WEEKLY TESTS – score tracker (fill yellow cells)"; wm["A1"].font = F(True, 12, "1F4E3D")
    B = C["bench"]
    hdr(wm, 2, ["Mock", "Date", "Paper", "Max Marks", "Marks Scored", "%", f"Benchmark ({B}%)", "Gap", "Time taken (min)", "Top 3 mistakes / topics to fix"])
    rr = 3
    for n, lst in C["mocks"].items():
        st = rr
        for d, ps in lst:
            for p in ps:
                vals = [f"Mock {n}", d, PAPERS[p][0], 100]
                for cc, v in enumerate(vals, 1): wm.cell(row=rr, column=cc, value=v)
                wm.cell(row=rr, column=2).number_format = "DD-MMM-YY"
                wm.cell(row=rr, column=5).fill = INP; wm.cell(row=rr, column=9).fill = INP; wm.cell(row=rr, column=10).fill = INP
                wm.cell(row=rr, column=6, value=f'=IF(E{rr}="","",E{rr}/D{rr})').number_format = "0%"
                wm.cell(row=rr, column=7, value=f"=D{rr}*{B/100}")
                wm.cell(row=rr, column=8, value=f'=IF(E{rr}="","",E{rr}-G{rr})')
                for cc in range(1, 11): c = wm.cell(row=rr, column=cc); c.font = F(size=9); c.border = BORDER; c.alignment = WRAP
                wm.cell(row=rr, column=3).fill = SF.get(p, SUBF)
                rr += 1
        wm.cell(row=rr, column=1, value=f"Mock {n} – AGGREGATE")
        wm.cell(row=rr, column=4, value=f"=SUM(D{st}:D{rr-1})")
        wm.cell(row=rr, column=5, value=f'=IF(COUNT(E{st}:E{rr-1})=0,"",SUM(E{st}:E{rr-1}))')
        wm.cell(row=rr, column=6, value=f'=IF(E{rr}="","",E{rr}/D{rr})').number_format = "0%"
        wm.cell(row=rr, column=7, value=f"=D{rr}*{B/100}")
        wm.cell(row=rr, column=8, value=f'=IF(E{rr}="","",E{rr}-G{rr})')
        wm.cell(row=rr, column=10, value=f'=IF(E{rr}="","",IF(COUNTIF(E{st}:E{rr-1},"<40")>0,"A paper is below 40 – fix it first",IF(F{rr}>={B/100},"On target",IF(F{rr}>=0.5,"Close – push weakest paper","Pass zone – re-plan"))))')
        for cc in range(1, 11): c = wm.cell(row=rr, column=cc); c.font = F(True, 9); c.border = BORDER; c.fill = SUBF; c.alignment = WRAP
        rr += 2
    wm.cell(row=rr, column=1, value="WEEKLY SUNDAY TESTS").font = F(True, 11); rr += 1
    hdr(wm, rr, ["Week", "Test date", "Chapters covered", "Max Marks", "Marks Scored", "%", "Target (75%)", "Gap", "Time taken (min)", "Errors logged / action"]); rr += 1
    wk = 1
    for x in rows:
        if x["s1"][0] == "Test":
            wm.cell(row=rr, column=1, value=f"Week {wk}")
            wm.cell(row=rr, column=2, value=x["date"]).number_format = "DD-MMM-YY"
            wm.cell(row=rr, column=3, value=x["s1"][2].split("\n")[0].split(": ", 1)[-1])
            wm.cell(row=rr, column=4, value=100).fill = INP; wm.cell(row=rr, column=5).fill = INP
            wm.cell(row=rr, column=6, value=f'=IF(E{rr}="","",E{rr}/D{rr})').number_format = "0%"
            wm.cell(row=rr, column=7, value=f"=D{rr}*0.75")
            wm.cell(row=rr, column=8, value=f'=IF(E{rr}="","",E{rr}-G{rr})')
            wm.cell(row=rr, column=9).fill = INP; wm.cell(row=rr, column=10).fill = INP
            for cc in range(1, 11): c = wm.cell(row=rr, column=cc); c.font = F(size=9); c.border = BORDER; c.alignment = WRAP
            wm.row_dimensions[rr].height = 30; rr += 1; wk += 1
    for col, w in zip("ABCDEFGHIJ", [20, 11, 44, 9, 10, 7, 13, 9, 10, 40]):
        wm.column_dimensions[col].width = w
    wm.freeze_panes = "A3"

    # Exam Strategy
    wr = wb.create_sheet("Exam Strategy")
    wr["A1"] = "EXAM STRATEGY – paper-wise"; wr["A1"].font = F(True, 12, "1F4E3D")
    hdr(wr, 2, ["Paper", "Pattern", "Target", "Time plan in the hall", "Where marks are won", "Where marks are lost"])
    for i, p in enumerate(C["papers"]):
        a, b, c, dd = STRAT[p]
        for cc, v in enumerate([PAPERS[p][0], a, f"{B}+ / 100", b, c, dd], 1):
            x = wr.cell(row=3 + i, column=cc, value=v); x.font = F(size=9); x.border = BORDER; x.alignment = WRAP
        wr.row_dimensions[3 + i].height = 90
    rr = 4 + len(C["papers"])
    tg = [
        ("Pass criteria",  "At least 40% in every paper AND 50% aggregate (per group for Inter and Final; across all four papers for Foundation)."),
        ("Target of this plan", C["bench_label"] + ". " + C["note"]),
        ("Mock benchmark", f"Mock 1 ≥ 50%, Mock 2 ≥ 55%, Mock 3 ≥ {B}% aggregate; no paper below 45 in Mock 3."),
    ]
    for a, b in tg:
        wr.cell(row=rr, column=1, value=a).font = F(True, 9)
        wr.cell(row=rr, column=2, value=b).font = F(size=9)
        wr.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
        wr.row_dimensions[rr].height = 36
        for cc in range(1, 7): wr.cell(row=rr, column=cc).border = BORDER; wr.cell(row=rr, column=cc).alignment = WRAP
        rr += 1
    rr += 1
    wr.cell(row=rr, column=1, value="NON-NEGOTIABLE HABITS").font = F(True, 11); rr += 1
    for h in [
        "1. Error Log: every mistake from study, tests and mocks, with the correct provision/approach. Re-read before every test.",
        "2. Recap discipline: morning recap → session recap → weekly recap. Skipping recaps is the most common reason Phase 1 is forgotten by May.",
        "3. One-page summary per module: section numbers, case names, formula sheets. Use only these for Revision 2 and the day-before skim.",
        "4. Law and formulas are learned by WRITING. Write each key section or formula from memory, then compare with the material.",
        "5. Objective questions are 30 marks of every Inter and Final paper (all of Foundation): do 10 MCQs per module in Revision 1 and timed MCQ sets in Revision 2.",
        "6. Mocks at real exam conditions. Never pause a mock.",
        "7. Backlog goes into Sunday review — never pushes Monday's plan or a mock date.",
        "8. Sleep 7–7.5 h. An 8-day exam window is a stamina event.",
    ]:
        c = wr.cell(row=rr, column=1, value=h); c.font = F(size=9); c.alignment = WRAP
        wr.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
        wr.row_dimensions[rr].height = 28; rr += 1
    for col, w in zip("ABCDEF", [34, 36, 12, 44, 44, 44]):
        wr.column_dimensions[col].width = w

    for w in wb.worksheets:
        w.page_setup.orientation = "landscape"; w.page_setup.fitToWidth = 1
        w.page_setup.fitToHeight = 0; w.sheet_properties.pageSetUpPr.fitToPage = True
    wt.print_title_rows = "2:2"

    os.makedirs("../excel", exist_ok=True)
    path = "../excel/" + C["file"]; wb.save(path); return path




# ──────────────────────────────────────────────────────────────────────────────
# JSON export — same structure the web app (inter_template.html) reads
# ──────────────────────────────────────────────────────────────────────────────
# First paper-day of each attempt window. June 2027 is TENTATIVE (not yet published by ICMAI);
# Dec 2027 and June 2028 follow ICMAI's usual windows and are estimates.
ATTEMPTS = [
    ("jun27", "June 2027",     "2027-01-01", {"adv": D(2027, 6, 11), "fnd": D(2027, 6, 14)},
     "Tentative — ICMAI has not published the June 2027 schedule yet. Dates follow its usual pattern (8 back-to-back days for Inter and Final, one day for Foundation); verify at icmai.in."),
    ("dec27", "December 2027", "2027-07-01", {"adv": D(2027, 12, 10), "fnd": D(2027, 12, 13)},
     "Estimated — based on ICMAI's usual December window; verify at icmai.in."),
    ("jun28", "June 2028",     "2028-01-01", {"adv": D(2028, 6, 11), "fnd": D(2028, 6, 14)},
     "Estimated — based on ICMAI's usual June window; verify at icmai.in."),
]
BASE_START = {"adv": D(2027, 6, 11), "fnd": D(2027, 6, 14)}   # first paper-day of the June 2027 baseline in cma_data.xlsx

FND_LEVELS = [[0, "Aspirant"], [150, "Concept Builder"], [400, "Problem Solver"], [800, "Chapter Master"],
              [1400, "Revision Ready"], [2200, "Mock Crusher"], [3200, "Exam Ready"], [4500, "Foundation Topper"]]
ADV_LEVELS = [[0, "Aspirant"], [500, "Student"], [1500, "Scholar"], [3000, "Achiever"],
              [6000, "Topper"], [10000, "Champion"], [20000, "Legend"]]

TIPS_FND = [
    ["Never leave an MCQ blank.", "CMA Foundation papers are 50 MCQs with no negative marking, so a guess can only help. Fill every bubble before time is called."],
    ["Pass needs 40 AND 50%.", "You need at least 40% in every paper and 50% in aggregate. Never write off a paper you think is 'safe' or 'hopeless'."],
    ["Train for a long day.", "All four papers fall on one day: two before lunch and two after. Practise two papers back to back so the real day feels familiar."],
    ["Business Communication is cheap marks.", "It is about 20% of Paper 1 and needs formats and vocabulary, not long derivations. Finish it early."],
    ["Statistics carries more than Mathematics.", "In Paper 3, Business Statistics is about 60% of the paper. Give Central Tendency, Correlation and Probability extra time."],
    ["One minute twelve seconds.", "A paper is 50 MCQs in 1 hour. Practise at that pace from Revision 1 so speed is a habit, not a surprise."],
    ["Yesterday first.", "The morning recap costs 30 minutes and saves hours of re-reading in April. Recall before you re-read."],
    ["Your Error Log is your syllabus.", "From Revision 1, the mistakes you have already made are the most likely ones you will make again."],
    ["Formulas on one page.", "Keep one formula sheet for Paper 3 and one for Paper 2 (accounting and costing). Read them every morning in the last week."],
    ["Accounting is practice, not reading.", "Paper 2 is learned with a pencil. Do the entries yourself before looking at the solution."],
    ["Mocks are rehearsals.", "Sit every mock at the real time. The hall should feel familiar on exam day."],
    ["Sleep is study.", "Memory consolidates overnight. Seven to eight hours the night before revision is part of the plan."],
    ["Small wins compound.", "Tick one task, then the next. A day at 80% is still a streak kept."],
    ["Consistency beats intensity.", "There is no heroic day in this plan — there are a hundred ordinary ones, done."],
]
TIPS_ADV = [
    ["Pass needs 40 AND 50%.", "You need at least 40% in every paper and 50% in aggregate for the group. Never ignore a paper you think is 'safe'."],
    ["30 MCQs first.", "Every paper opens with 30 objective questions. A focused 30–35 minute block banks those marks before the descriptive questions."],
    ["Read all seven, answer five.", "Read every descriptive question first, then choose the five you can write best. Do not spend time on a sixth."],
    ["Follow the section weights.", "ICMAI publishes the weightage of every section. Split your hall time in the same proportion."],
    ["Show your working.", "In numericals, working notes and stated formulas earn step marks even when the final figure is off."],
    ["Cite the section.", "In law and tax answers, the Act name, section number and the rule come first — then apply it to the facts."],
    ["Provision, facts, application, conclusion.", "Use the same four steps in every case-based answer. The conclusion line is where most students drop marks."],
    ["Yesterday first.", "The morning recap costs 30 minutes and saves hours of re-reading in April. Recall before you re-read."],
    ["Your Error Log is your syllabus.", "From Revision 1, the mistakes you have already made are the most likely ones you will make again."],
    ["Amendments are marks.", "Tax and law papers change every year. Keep a one-page amendments list for each and read it in the last week."],
    ["One page per chapter.", "Your session recaps build the summary sheets you will use in the last week. Write them for your future self."],
    ["Ten numericals a chapter.", "In first reading, solve at least ten problems per numerical chapter before moving on. Reading is not practice."],
    ["Mocks are rehearsals.", "Sit every mock at the real time, for the real duration. The hall should feel familiar on exam day."],
    ["Target 60+, not just 40.", "40 is the floor per paper and 50% the floor per group. Aim for 60+ so one bad paper does not sink the group."],
    ["Buffer means catch-up.", "If a day slips, clear it in Sunday's review block — never push it onto Monday."],
    ["Sleep is study.", "Memory consolidates overnight. Seven to eight hours the night before revision is part of the plan."],
    ["Small wins compound.", "Tick one task, then the next. A day at 80% is still a streak kept."],
    ["Consistency beats intensity.", "There is no heroic day in this plan — there are a hundred ordinary ones, done."],
]
TIP_BOTH = ["Eight days, no gap.", "Both groups run on eight consecutive days. Sit Mock 3 in exam order, protect your sleep, and plan food and travel for the whole window."]


def export(pid, C, subs, rows):
    KEYRE = re.compile(r"^([A-Z]+) Ch (\d+):")
    lv = C["level"]; adv = lv != "fnd"
    days = []
    for x in rows:
        sess = []
        for sx in (x["s1"], x["s2"]):
            if not sx[0] and not sx[2]: continue
            items = []
            for line in str(sx[2]).split("\n"):
                line = line.strip()
                if not line: continue
                mm = KEYRE.match(line); hm = re.search(r"\[([\d.]+)h\]\s*$", line)
                items.append({"t": re.sub(r"\s*\[[\d.]+h\]\s*$", "", line),
                               "k": f"{mm.group(1)}-{mm.group(2)}" if mm else None,
                               "h": float(hm.group(1)) if hm else None})
            sess.append({"s": sx[0], "h": sx[1], "items": items})
        days.append({"d": x["date"].isoformat(), "p": x["phase"], "h": x["hours"],
                     "rh": x["recap_h"], "recap": x["recap"], "sess": sess})
    chap = [{"k": f"{s}-{no}", "s": s, "no": no, "n": name,
              "marks": IMP[s][no][0], "pr": IMP[s][no][1]}
             for s in subs for no, name, _ in CH[s]]

    syl = {}
    for s in subs:
        syl[s] = [{"no": no, "n": name, "pr": IMP[s][no][1], "marks": IMP[s][no][0],
                   "u": [[u, h] for u, h in units]}
                  for no, name, units in CH[s]]

    mock_cycles = [[ps for _, ps in C["mocks"][n]] for n in sorted(C["mocks"])]

    # dayBefore: every "<paper> + Rest" day in the baseline; papers without one get the generic text
    day_before = {}
    for d, sessions in C["final"].items():
        if len(sessions) == 2 and sessions[1][0] == "Rest":
            day_before[sessions[0][0]] = [sessions[0][2], sessions[1][2]]
    for p in C["papers"]:
        day_before.setdefault(p, [
            f"DAY BEFORE {PAPERS[p][0].split(' – ')[0].upper()} – {SUBJECTS[p][0]} only: {FOCUS[p]}; 30 MCQs timed",
            "Stop by 8 pm. Pack admit card, ID, pens. Sleep 8 h"])

    # finalPre: the final-revision days before the day-before-first-paper
    eve = min(PAPERS[p][2] for p in C["papers"]) - dt.timedelta(1)
    final_pre = [[[s[0], s[1], s[2]] for s in C["final"][d]]
                 for d in sorted(C["final"]) if d < eve and C["final"][d][1][0] != "Rest"]

    first_key = "fnd" if not adv else "adv"
    dates_by_att = {}
    attempts = []
    for aid, label, dstart, starts, source in ATTEMPTS:
        shift = starts[first_key] - BASE_START[first_key]
        dates = {p: (PAPERS[p][2] + shift).isoformat() for p in C["papers"]}
        attempts.append({"id": aid, "label": label, "confirmed": False, "defaultStart": dstart,
                         "source": source, "restudy": [], "dates": dates})

    def slot_for(p):
        if lv != "fnd": return SLOT[lv]
        return "10:00 am–12:00 noon" if int(re.sub(r"\D", "", PAPERS[p][0].split(" – ")[0])) <= 2 else "2:00–4:00 pm"
    papers_cfg = [{"code": p, "name": PAPERS[p][0], "date": PAPERS[p][2].isoformat(), "subs": PAPERS[p][1],
                   "dur": DUR[lv], "time": f"{PAPER_TIME[lv]}, {slot_for(p)}",
                   "start": START_HHMM[lv], "pre": EXAM_PRE[lv]} for p in C["papers"]]

    tips = (TIPS_ADV + ([TIP_BOTH] if len(C["papers"]) == 8 else [])) if adv else TIPS_FND
    cfg = {
        "id": pid, "title": C["title"], "short": C["short"], "body": "ICMAI",
        "bench": C["bench"], "benchLabel": C["bench_label"], "note": C["note"],
        "exemption": False,
        "subjects": subs,
        "papers": papers_cfg,
        "blocks": [list(b) for b in C["blocks"]],
        "mocks": {str(n): [[d.isoformat(), ps] for d, ps in lst] for n, lst in C["mocks"].items()},
        "mockCycles": mock_cycles,
        "examEvening": {},
        "dayBefore": day_before,
        "finalPre": final_pre,
        "r1": "REVISION 1: re-read concept notes, re-solve ICMAI study material illustrations, PYQs (last 4 attempts), RTP; 10 MCQs per chapter",
        "r2": "REVISION 2: one-page summary / formula sheet, MTP questions, timed MCQ drill, weak-area fix",
        "testDesc": ("ICMAI pattern: 50 MCQs from this week's chapters, timed at 72 seconds each" if not adv
                     else "ICMAI pattern: 30 MCQs + descriptive / numerical questions from this week's chapters"),
        "special": C["special"],
        "attempts": attempts,
        "presets": PRESETS_ADV if adv else PRESETS_FND,
        "tiers": TIERS_ADV if adv else TIERS_FND,
        "levels": ADV_LEVELS if adv else FND_LEVELS,
        "tips": tips,
    }
    out = f"plan_{pid.replace('-', '_')}.json"
    json.dump({"cfg": cfg, "syl": syl, "days": days, "chapters": chap},
              open(out, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    return out


if __name__ == "__main__":
    for pid in sys.argv[1:] or list(PLANS):
        C, subs, rows, EX = build(pid)
        empty = [x["date"] for x in rows if not (x["s1"][0] or x["s1"][2]) and not (x["s2"][0] or x["s2"][2])]
        assert not empty, f"{pid}: days with nothing planned: {empty[:5]}"
        p = workbook(pid, C, subs, rows, EX)
        j = export(pid, C, subs, rows)
        print(f"{pid:22} {len(rows):3} days  {sum(x['hours'] for x in rows):7.1f} h  {j}  {p}")
