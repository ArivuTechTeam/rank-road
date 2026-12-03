"""
CS Executive planning engine — adapted from gen_inter.py.

Produces:
  plan_cs_g1.json    Group 1 (JIGL, CLP, SBILL, CAFM)
  plan_cs_g2.json    Group 2 (CMSL, ECIPL, TLP)
  plan_cs_both.json  Both groups

Data comes from cs_executive_data.xlsx via cs_data_loader.py.

Usage:
    cd source
    python cs_gen.py               # all three plans
    python cs_gen.py g1            # Group 1 only
"""
import sys, json, re, datetime as dt, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

from cs_data_loader import SUBJECTS, PAPERS, GROUP_MAP, CH, IMP

D   = dt.date
P   = "PYQ + RTP/MTP practice"

def dr(a, b):
    d = a
    while d <= b:
        yield d; d += dt.timedelta(1)

# ──────────────────────────────────────────────────────────────────────────────
# Plan configs — mirrors PLANS in gen_inter.py
# Study hours: (weekday_hrs, sunday_hrs) keyed by month number
# ──────────────────────────────────────────────────────────────────────────────
PLANS = {
  "g1": dict(
    title="CS Executive Group I", short="CS Exec Group I",
    file="CS_Executive_Group1_Jun2027_Timetable.xlsx",
    # Group 1 papers: JIGL, CLP, SBILL, CAFM
    papers=["JIGL", "CLP", "SBILL", "CAFM"],
    # Study blocks: finish two subjects together before moving to the next pair
    blocks=[("JIGL", "CLP"), ("SBILL", "CAFM")],
    hours={1:(8,4), 2:(8,4), 3:(10,5), 4:(10,5), 5:(12,6), 6:(12,6)},
    p1_end=D(2027, 4, 30),   buffer=D(2027, 5, 1),
    mocks={
      1: [(D(2027, 5,  2), ["JIGL"]), (D(2027, 5,  3), ["CLP"]),
          (D(2027, 5,  4), ["SBILL"]), (D(2027, 5, 5), ["CAFM"])],
      2: [(D(2027, 5, 19), ["JIGL"]), (D(2027, 5, 20), ["CLP"]),
          (D(2027, 5, 21), ["SBILL"]), (D(2027, 5, 22), ["CAFM"])],
      3: [(D(2027, 5, 29), ["JIGL"]), (D(2027, 5, 30), ["CLP"]),
          (D(2027, 5, 31), ["SBILL"]), (D(2027, 6,  1), ["CAFM"])],
    },
    r1=(D(2027, 5,  6), D(2027, 5, 18)),
    r2=(D(2027, 5, 23), D(2027, 5, 28)),
    final={
      D(2027, 6,  1): [("JIGL",  6, "FINAL REVISION – JIGL: statutes list, landmark cases, key sections from Arbitration, Contract, NI Act; 30 MCQs timed"),
                       ("CLP",   6, "FINAL REVISION – CLP: Sec number sheet (Part I), meeting procedures, director duties; 30 MCQs")],
      D(2027, 6,  3): [("SBILL", 6, "FINAL REVISION – SBILL: LLP, Startups, MSME, Labour Codes key provisions; 30 MCQs"),
                       ("CAFM",  6, "FINAL REVISION – CAFM: Accounting entries formats + FM formulas sheet; 30 MCQs timed")],
      D(2027, 6,  5): [("JIGL",  9, "DAY BEFORE PAPER 1 – JIGL only: Interpretation rules, Contract law, Arbitration summary sheet; 30 MCQs timed"),
                       ("Rest",  3, "Stop by 8 pm. Pack admit card, calculator, pens. Sleep 8 h")],
      D(2027, 6,  7): [("CLP",   9, "DAY BEFORE PAPER 2 – CLP only: Part I section numbers + Part II meetings/directors; 30 MCQs"),
                       ("Rest",  3, "Stop by 8 pm")],
      D(2027, 6,  9): [("SBILL", 9, "DAY BEFORE PAPER 3 – SBILL only: LLP Act, Labour Codes, Startup/MSME; 30 MCQs"),
                       ("Rest",  3, "Stop by 8 pm")],
      D(2027, 6, 11): [("CAFM",  9, "DAY BEFORE PAPER 4 – CAFM only: Accounting entries + FM computations; 30 MCQs timed"),
                       ("Rest",  3, "Stop by 8 pm")],
    },
    bench=60, bench_label="Pass + distinction zone (60+)",
    note="CS Executive pass criteria: 40 in each paper AND 50% aggregate per group. This plan targets 60+ per paper for distinction-level performance.",
    special=[
      ("CLP", "Company Act expert", "CLP Ch 4 – Shares & Share Capital: every unit ticked", "CLP-4"),
      ("TLP_NA", "Tax champion", "TLP Ch 3 – Salary: every unit ticked", "TLP-3"),
    ],
  ),
  "g2": dict(
    title="CS Executive Group II", short="CS Exec Group II",
    file="CS_Executive_Group2_Jun2027_Timetable.xlsx",
    papers=["CMSL", "ECIPL", "TLP"],
    blocks=[("CMSL", "ECIPL"), ("TLP", "TLP")],   # TLP is solo; handled by allocate
    hours={1:(8,4), 2:(8,4), 3:(10,5), 4:(10,5), 5:(12,6), 6:(12,6)},
    p1_end=D(2027, 4, 30), buffer=D(2027, 5, 1),
    mocks={
      1: [(D(2027, 5,  2), ["CMSL"]), (D(2027, 5,  3), ["ECIPL"]), (D(2027, 5,  4), ["TLP"])],
      2: [(D(2027, 5, 19), ["CMSL"]), (D(2027, 5, 20), ["ECIPL"]), (D(2027, 5, 21), ["TLP"])],
      3: [(D(2027, 5, 29), ["CMSL"]), (D(2027, 5, 30), ["ECIPL"]), (D(2027, 5, 31), ["TLP"])],
    },
    r1=(D(2027, 5,  6), D(2027, 5, 18)),
    r2=(D(2027, 5, 23), D(2027, 5, 28)),
    final={
      D(2027, 6,  1): [("CMSL",  6, "FINAL REVISION – CMSL: SEBI Act, ICDR, Takeover, Insider Trading key provisions; 30 MCQs"),
                       ("ECIPL", 6, "FINAL REVISION – ECIPL: FEMA, Competition Act, IP Laws key provisions; 30 MCQs")],
      D(2027, 6,  3): [("TLP",   6, "FINAL REVISION – TLP: IT computation formats + GST charts + Customs procedure; 30 MCQs"),
                       ("CMSL",  6, "FINAL REVISION – CMSL weak chapters + LODR, IFSCA")],
      D(2027, 6,  5): [("CMSL",  9, "DAY BEFORE PAPER 5 – CMSL only: SEBI regulations summary; 30 MCQs timed"),
                       ("Rest",  3, "Stop by 8 pm")],
      D(2027, 6,  7): [("ECIPL", 9, "DAY BEFORE PAPER 6 – ECIPL only: FEMA, IP Laws, Competition Act; 30 MCQs"),
                       ("Rest",  3, "Stop by 8 pm")],
      D(2027, 6,  9): [("TLP",   9, "DAY BEFORE PAPER 7 – TLP only: IT computation + GST ITC/returns + Customs; 30 MCQs"),
                       ("Rest",  3, "Stop by 8 pm")],
    },
    bench=60, bench_label="Pass + distinction zone (60+)",
    note="CS Executive pass criteria: 40 in each paper AND 50% aggregate per group. This plan targets 60+ per paper.",
    special=[
      ("CMSL", "Markets master",  "CMSL Ch 7 – Takeovers: every unit ticked", "CMSL-7"),
      ("TLP",  "Tax champion",    "TLP Ch 5 – PGBP: every unit ticked",       "TLP-5"),
    ],
  ),
  "both": dict(
    title="CS Executive Both Groups", short="CS Exec Both Groups",
    file="CS_Executive_BothGroups_Jun2027_Timetable.xlsx",
    papers=["JIGL", "CLP", "SBILL", "CAFM", "CMSL", "ECIPL", "TLP"],
    blocks=[("JIGL", "CLP"), ("SBILL", "CAFM"), ("CMSL", "ECIPL"), ("TLP", "TLP")],
    hours={1:(10,5), 2:(10,5), 3:(11,5), 4:(11,5), 5:(12,6), 6:(12,6)},
    p1_end=D(2027, 4, 30), buffer=D(2027, 5, 1),
    mocks={
      1: [(D(2027, 5,  2) + dt.timedelta(i), [p])
          for i, p in enumerate(["JIGL", "CLP", "SBILL", "CAFM", "CMSL", "ECIPL", "TLP"])],
      2: [(D(2027, 5, 15) + dt.timedelta(i), [p])
          for i, p in enumerate(["JIGL", "CLP", "SBILL", "CAFM", "CMSL", "ECIPL", "TLP"])],
      3: [(D(2027, 5, 26), ["JIGL", "CLP"]),
          (D(2027, 5, 27), ["SBILL", "CAFM"]),
          (D(2027, 5, 28), ["CMSL", "ECIPL"]),
          (D(2027, 5, 29), ["TLP"])],
    },
    r1=(D(2027, 5,  9), D(2027, 5, 14)),
    r2=(D(2027, 5, 22), D(2027, 5, 25)),
    final={
      D(2027, 5, 30): [("JIGL",  6, "FINAL REVISION – JIGL: statutes list, Interpretation, Contract, Arbitration; 30 MCQs"),
                       ("CLP",   6, "FINAL REVISION – CLP: Part I sections + Part II meetings/directors; 30 MCQs")],
      D(2027, 5, 31): [("SBILL", 6, "FINAL REVISION – SBILL: LLP, Labour Codes, Startups; 30 MCQs"),
                       ("CAFM",  6, "FINAL REVISION – CAFM: Accounting entries + FM formulas; 30 MCQs")],
      D(2027, 6,  1): [("CMSL",  6, "FINAL REVISION – CMSL: SEBI regulations, Takeover, Insider Trading; 30 MCQs"),
                       ("ECIPL", 6, "FINAL REVISION – ECIPL: FEMA, Competition, IP Laws; 30 MCQs")],
      D(2027, 6,  3): [("TLP",   6, "FINAL REVISION – TLP: IT computations + GST charts + Customs; 30 MCQs"),
                       ("JIGL",  6, "FINAL REVISION – JIGL weak chapters + Constitution, Evidence")],
      D(2027, 6,  5): [("JIGL",  9, "DAY BEFORE PAPER 1 – JIGL only: summary sheet + 30 MCQs timed"),
                       ("Rest",  3, "Stop by 8 pm. Pack admit card. Sleep 8 h")],
      D(2027, 6,  7): [("CLP",   9, "DAY BEFORE PAPER 2 – CLP only: 30 MCQs timed"),
                       ("Rest",  3, "Stop by 8 pm")],
      D(2027, 6,  9): [("SBILL", 9, "DAY BEFORE PAPER 3 – SBILL only: 30 MCQs timed"),
                       ("Rest",  3, "Stop by 8 pm")],
      D(2027, 6, 11): [("CAFM",  9, "DAY BEFORE PAPER 4 – CAFM only: 30 MCQs timed"),
                       ("Rest",  3, "Stop by 8 pm")],
      D(2027, 6, 13): [("CMSL",  9, "DAY BEFORE PAPER 5 – CMSL only: 30 MCQs timed"),
                       ("Rest",  3, "Stop by 8 pm")],
      D(2027, 6, 15): [("ECIPL", 9, "DAY BEFORE PAPER 6 – ECIPL only: 30 MCQs timed"),
                       ("Rest",  3, "Stop by 8 pm")],
      D(2027, 6, 17): [("TLP",   9, "DAY BEFORE PAPER 7 – TLP only: 30 MCQs timed"),
                       ("Rest",  3, "Stop by 8 pm")],
    },
    bench=60, bench_label="Distinction zone (60+ per paper)",
    note="Candidates passing both groups in a single attempt are eligible for the ICSI merit list / All-India Rank. This plan targets 60+ in every paper.",
    special=[
      ("CLP",  "Company Act expert", "CLP Ch 4 – Shares & Share Capital: every unit ticked", "CLP-4"),
      ("CMSL", "Markets master",     "CMSL Ch 7 – Takeovers: every unit ticked",             "CMSL-7"),
    ],
  ),
}

PAPER_TIME = "3 h + 15 min reading time, 100 marks"

PRIO = {"High": 1.25, "Medium": 1.0, "Low": 0.75}

# Target study effort per subject (proportional to paper weight / breadth)
TARGET = {
    "JIGL": 70, "CLP": 85, "SBILL": 70,
    "CAFM": 75, "CMSL": 60, "ECIPL": 50, "TLP": 75,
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
    EXAMS = {PAPERS[p][2]: p for p in C["papers"]}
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
                    lst.append({"label": f"{key} {nm} — REVISION 1: re-read concept notes, re-solve ICSI study material illustrations, PYQs (last 4 attempts), RTP; 10 case-scenario MCQs", "hours": max(1, round(tot * .42 * 2) / 2), "key": key})
                else:
                    lst.append({"label": f"{key} {nm} — REVISION 2: one-page summary/law provision sheet, MTP questions, timed MCQ drill, weak-area fix", "hours": max(1, round(tot * .30 * 2) / 2), "key": key})
            out[s] = lst
        return out

    def alloc_block(U, days, a, b):
        # if both subjects are the same (solo paper like TLP), assign all hours to it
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
    mock_src = {1: "ICSI MTP (or an ArivuPro full-syllabus test)", 2: "ICSI MTP Series 2", 3: "Latest ICSI question paper / RTP-based full test"}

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
                s1 = ("Test",   th,          f"WEEKLY TEST (timed, closed book): {kt}\nICSI pattern: MCQs + application/problem questions from this week's chapters")
                s2 = ("Review", hrs - rh - th, "Self-evaluate against ICSI suggested answers → Error Log → clear the week's backlog\nWEEKLY RECAP (last 45 min): read the one-page summary of EVERY chapter covered Mon–Sat; re-solve Error Log items; 15 min plan for next week")
            else:
                s1 = ("Test",   th,          f"WEEKLY REVISION TEST (timed): {kt}\nUse ICSI RTP / MTP questions of these chapters")
                s2 = ("Review", hrs - rh - th, "Evaluate → update Error Log & summary sheets → close pending revision items\nWEEKLY RECAP (last 45 min): summaries of every chapter revised Mon–Sat; re-solve Error Log items; 15 min plan")
        elif d == C["buffer"]:
            s1 = ("All",  2, "Prepare for Mock 1: statutes/section/SA lists, formula sheets for every paper — open-book-free recall")
            s2 = ("Rest", hrs - rh - 2, "Light skim of Error Log; sleep early. Mock 1 starts tomorrow.")
        elif d in MOCKDAY:
            n, ps = MOCKDAY[d]
            if len(ps) == 1:
                p = ps[0]
                s1 = (p, 5, f"MOCK {n} – {PAPERS[p][0]} ({PAPER_TIME})\nSit at exam conditions. Source: {mock_src[n]}\nThen 2 h: mark strictly against ICSI answers, fill Mock Tracker, log every lost mark in Error Log")
                lst = C["mocks"][n]; idx = [x[0] for x in lst].index(d)
                if idx < len(lst) - 1:
                    nx = lst[idx + 1][1][0]
                    s2 = (nx, hrs - rh - 5, f"Morning: revise {PAPERS[nx][0]} for tomorrow's mock (summary sheets + Error Log)")
                else:
                    s2 = ("All", hrs - rh - 5, f"Morning: fix the weakest 3 topics found across Mock {n} – re-solve, re-read")
            else:
                a, b = ps[0], ps[1]
                h1 = round((hrs - rh) / 2 * 4) / 4
                s1 = (a, h1,          f"MOCK {n} (morning, 9 am) – {PAPERS[a][0]}\nSource: {mock_src[n]}. Evaluate tonight: 1.5 h")
                s2 = (b, hrs - rh - h1, f"MOCK {n} (afternoon) – {PAPERS[b][0]}\nEvaluate tonight: 1.5 h; log every lost mark in Error Log")
        elif d in FINAL:
            a, b = FINAL[d]
            s1 = a; s2 = (b[0], b[1] - rh, b[2]); hrs = s1[1] + s2[1] + rh
        elif d in EXAMS:
            p  = EXAMS[d]
            s1 = (p, 3, f"EXAM – {PAPERS[p][0]} ({PAPER_TIME}). Morning: 1.5 h light skim of summary sheets only; reach centre early")
            s2 = ("Rest", 0, "No study after the paper. Do not discuss answers."); hrs = 3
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


STRAT = {
    "JIGL": ("MCQs + descriptive problem questions, 3 h. Mix of statute-based and case applications.",
             "MCQs first (35–40 min); then statute-application questions in 4 steps: Provision → Facts → Apply → Conclusion.",
             "Quote Act name, section and key phrase exactly; clear conclusions; note exceptions where relevant.",
             "Generic answers without provision reference; ignoring Arbitration or Contract Act (easy 20–25 marks); running out of time on Interpretation Statutes."),
    "CLP":  ("Descriptive + MCQs, 3 h. Part I Company Law 60 + Part II Company Procedures 40.",
             "Part I first (90 min), Part II (70 min), MCQs within each part first.",
             "Section numbers, days/%, quorum/majority rules stated precisely; clear Conclusion in case-study answers.",
             "Confusing Part I/II sections; vague meeting procedure answers; ignoring KMP/Annual Report (5–8 easy marks)."),
    "SBILL":("Descriptive + MCQs, 3 h. Part I Business setup 60 + Part II Labour Laws 40.",
             "Part I first; then Labour Codes — answer in provision + application format.",
             "Quote the Code name + section; LLP Act and Startup provisions are high-value; clear comparisons for conversion questions.",
             "Skipping Labour Codes as 'theory'; not knowing MSME threshold numbers; confusing LLP and company provisions."),
    "CAFM": ("Descriptive + MCQs, 3 h. Part I Accounting 60 + Part II FM 40.",
             "Part I numericals first (90 min) while fresh; then Part II FM (70 min); MCQs in each part first.",
             "Part I: clean journal entries, working notes, correct formats. Part II: formulas stated, decisions given (accept/reject).",
             "Skipping FM as 'CA repeat'; balance sheet errors from missing entries; not concluding FM decisions."),
    "CMSL": ("Descriptive + MCQs, 3 h. Part I Capital Market 40 + Part II Securities Laws 60.",
             "Part II (Securities Laws) is higher marks — attempt first if confident; MCQs across both parts first.",
             "SEBI regulation name + regulation number quoted; Takeover open-offer thresholds stated; LODR timelines exact.",
             "Confusing ICDR vs LODR; skipping IFSCA (easy 3–5 marks); vague insider trading answers without 'UPSI' definition."),
    "ECIPL":("Descriptive + MCQs, 3 h. Part I Economic/Commercial Laws 60 + Part II IP Laws 40.",
             "Part II IP Laws is predictable — attempt after Part I; MCQs first.",
             "FEMA: residential status test exact; Competition Act: relevant market definition; IP: distinctively quote the right Act.",
             "Mixing FEMA and FCRA; vague Competition Act answers without 'relevant market'; underestimating IP Laws (12–16 marks)."),
    "TLP":  ("Descriptive + MCQs, 3 h. Part I Direct Tax 60 + Part II GST+Customs 40.",
             "Split 90 min / 70 min; computation questions first within each part; MCQs last.",
             "Step-by-step computation with section references; correct heads of income; GST answer: supply + rate + ITC ruling.",
             "Missing TDS / advance tax procedural marks; mixing up GST exemption and zero-rating; Customs valuation errors."),
}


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
    ws["A2"] = "ArivuPro Academy | ICSI New Scheme (Dec 2025 revisions applied) | Verify exam dates at icsi.edu"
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
        "8. IMPORTANT: If ICSI changes the exam dates, update the exam dates in cs_executive_data.xlsx (Papers sheet) and re-run python cs_build.py — the entire timetable regenerates automatically.",
    ]
    for i, g in enumerate(guide):
        c = ws.cell(row=4 + i, column=1, value=g)
        c.font = F(); c.alignment = WRAP
        ws.merge_cells(start_row=4 + i, start_column=1, end_row=4 + i, end_column=10)
        ws.row_dimensions[4 + i].height = 42
    r = 13
    ws.cell(row=r, column=1, value="KEY INPUTS").font = F(True, 11); r += 1
    hdr(ws, r, ["Item", "Value", "Note"])
    inp = [(f"Exam date – {PAPERS[p][0]}", PAPERS[p][2], "Verify at icsi.edu — update xlsx and rebuild if changed") for p in C["papers"]]
    hh  = C["hours"]
    inp += [
        ("Study hours – Jan–Feb (Mon–Sat / Sun)",  f"{hh[1][0]} / {hh[1][1]}",  "Sunday = weekly test + review + recap"),
        ("Study hours – Mar–Apr (Mon–Sat / Sun)",  f"{hh[3][0]} / {hh[3][1]}",  ""),
        ("Study hours – May–Jun (Mon–Sat / Sun)",  f"{hh[5][0]} / {hh[5][1]}",  "Mock and final-revision days run at full hours"),
        ("Starting point",  "ICSI study material reading done; self-study from Chapter 1", "ArivuPro assumption"),
        ("Source material", "ICSI Study Material, PYQs (last 4 attempts), RTP, MTP",       "icsi.edu / student portal"),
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
    leg = "Legend: " + " | ".join(f"{s} = {SUBJECTS[s][1]}" for s in subs if s in SUBJECTS) + " | PYQ = ICSI past-year questions; RTP/MTP = ICSI Revision Test Paper / Mock Test Paper."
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
    wc.cell(row=rr + 2, column=1, value="Chapter grouping follows ICSI study material (Dec 2025 revision). 'Approx marks' and hours are ArivuPro planning estimates; priority factor High ×1.25, Medium ×1.0, Low ×0.75. To update syllabus: edit cs_executive_data.xlsx and run python cs_build.py.").font = F(italic=True, size=9)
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
        ("Pass criteria",  "40 in each paper AND 50% aggregate per group. Exemption (60+): retained if that group is not cleared."),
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
        "3. One-page summary per chapter: statutes list, section numbers, case names, formula sheets. Use only these for Revision 2 and the day-before skim.",
        "4. Law is studied by WRITING provisions. Write each key section from memory, then compare with the material.",
        "5. 30% of every paper is MCQs: do 10 MCQs per chapter in Revision 1 and timed MCQ sets in Revision 2.",
        "6. Mocks at real exam conditions. Never pause a mock.",
        "7. Backlog goes into Sunday review — never pushes Monday's plan or a mock date.",
        "8. Sleep 7–7.5 h. A 7-paper attempt is a stamina event.",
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
# JSON export — same structure as gen_inter.py export()
# ──────────────────────────────────────────────────────────────────────────────
def export(pid, C, subs, rows):
    KEYRE = re.compile(r"^([A-Z]+) Ch (\d+):")
    days  = []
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

    # Build syl in the format ENGINE.units() expects: {code: [{no, n, pr, marks, u:[[desc, hrs],...]}]}
    syl = {}
    for s in subs:
        syl[s] = [{"no": no, "n": name, "pr": IMP[s][no][1], "marks": IMP[s][no][0],
                   "u": [[u, h] for u, h in units]}
                  for no, name, units in CH[s]]

    # Build mockCycles for the ENGINE (list of lists of paper-code groups, one per cycle)
    mock_cycles = []
    for n in sorted(C["mocks"].keys()):
        cycle = [ps for _, ps in C["mocks"][n]]
        mock_cycles.append(cycle)

    # Build dayBefore from C["final"] — days that have exactly one paper + "Rest" session
    day_before = {}
    for d, sessions in C["final"].items():
        if len(sessions) == 2 and sessions[1][0] == "Rest":
            paper_code = sessions[0][0]
            day_before[paper_code] = [sessions[0][2], sessions[1][2]]

    # Build examEvening — empty for CS (no post-exam study recommended)
    exam_evening = {}

    # finalPre — the final revision days (non-day-before days in C["final"])
    day_before_dates = set()
    for d, sessions in C["final"].items():
        if len(sessions) == 2 and sessions[1][0] == "Rest":
            day_before_dates.add(d)
    final_pre = []
    for d in sorted(d for d in C["final"] if d not in day_before_dates):
        sessions = C["final"][d]
        final_pre.append([[s[0], s[1], s[2]] for s in sessions])

    # CS attempt definitions
    import datetime as _dt
    exam_dates = {p: PAPERS[p][2].isoformat() for p in C["papers"]}
    def _shift(dates, months):
        out = {}
        for p, d in dates.items():
            dt = _dt.date.fromisoformat(d)
            m = dt.month + months
            y = dt.year + (m - 1) // 12
            m = (m - 1) % 12 + 1
            out[p] = _dt.date(y, m, dt.day).isoformat()
        return out
    dec27_dates = _shift(exam_dates, 6)
    jun28_dates = _shift(exam_dates, 12)
    attempts = [
        {
            "id": "jun27",
            "label": "June 2027",
            "confirmed": True,
            "defaultStart": "2027-01-01",
            "source": "ICSI Official Examination Notice – June 2027 Session",
            "restudy": [],
            "dates": exam_dates
        },
        {
            "id": "dec27",
            "label": "December 2027",
            "confirmed": False,
            "defaultStart": "2027-07-01",
            "source": "Estimated — verify at icsi.edu",
            "restudy": [],
            "dates": dec27_dates
        },
        {
            "id": "jun28",
            "label": "June 2028",
            "confirmed": False,
            "defaultStart": "2028-01-01",
            "source": "Estimated — verify at icsi.edu",
            "restudy": [],
            "dates": jun28_dates
        },
    ]

    # Study-hour presets (mirrors CA's preset structure)
    presets = [
        {"id": "full",    "name": "Full-time (recommended)", "desc": "The standard ArivuPro CS plan"},
        {"id": "working", "name": "Working / articleship",   "desc": "Office hours throughout; more hours in the last 2 months"}
    ]

    # Build tiers from the plan's hours dict
    # hours = {month_num: (weekday_hrs, sunday_hrs)}  — convert to tier format
    h = C["hours"]
    far_hrs    = list(h[1])   # Jan
    near3_hrs  = list(h[3])   # Mar
    near2_hrs  = list(h[5])   # May
    near1_hrs  = list(h[6])   # Jun (exam month — same as May for CS)
    # Insert Saturday as same as weekday (CS plan doesn't distinguish Sat separately)
    def tier_row(wk, sun): return [wk, wk, sun]
    tiers = {
        "full": {
            "far": tier_row(*h[1]),
            "3":   tier_row(*h[3]),
            "2":   tier_row(*h[5]),
            "1":   tier_row(*h[6])
        },
        "working": {
            "far": tier_row(5, h[1][1]),
            "3":   tier_row(6, h[3][1]),
            "2":   tier_row(8, h[5][1]),
            "1":   tier_row(10, h[6][1])
        }
    }

    CS_LEVELS = [[0,"Aspirant"],[300,"Concept Builder"],[900,"Case Cracker"],[1800,"Law Scholar"],[3000,"Exam Ready"],[4500,"Pass Zone"],[6500,"Distinction Holder"]]
    CS_TIPS = [
        ["Quote the provision.", "Open every answer with the Act name, section number and the rule — then apply it to the facts. Examiners look for the provision first."],
        ["Provision, facts, analysis, conclusion.", "Every case-based answer uses the same four steps. The conclusion line is where most students drop marks."],
        ["MCQs: never leave blank.", "Every CS Executive paper has objective questions with no negative marking — attempt every single one."],
        ["Yesterday first.", "The morning recap costs 30 minutes and saves hours of re-reading in April. Recall before you re-read."],
        ["Write the section number.", "In law papers, citing the exact section and sub-section is worth marks on its own. Memorise the key numbers."],
        ["Your Error Log is your syllabus.", "From Revision 1, the mistakes you have already made are the most likely ones you will make again."],
        ["Pass needs 40 AND 50%.", "CS Executive: 40 in each paper AND 50% aggregate per group. Never ignore a paper you think is 'safe'."],
        ["Amendments are marks.", "Recent legislative changes are asked almost every session. Keep a one-page amendments list for every paper."],
        ["Subjects overlap.", "Many provisions connect across papers (CLP–CMSL, JIGL–SBILL). Link them in your summary sheets."],
        ["Sunday is a mirror.", "The weekly test shows what actually stuck. Score it honestly and fix the gap before Monday."],
        ["Small wins compound.", "Tick one task, then the next. A day at 80% is still a streak kept."],
        ["Sleep is study.", "Memory consolidates overnight. Seven to eight hours the night before revision is part of the plan."],
        ["Key provisions on one page.", "A single section-number sheet, read every morning in the final week, is worth an hour in the exam hall."],
        ["Case answers need a conclusion.", "Apply the law to the facts — always end with a clear decision. Don't leave the examiner to infer it."],
        ["Buffer means catch-up.", "If a day slips, clear it in Sunday's review block — never push it onto Monday."],
        ["MCQ drill in Revision 2.", "Timed MCQ sets in the last two weeks build the speed you need in the hall."],
        ["Mocks are rehearsals.", "Sit every mock at the real time, for the real duration. The hall should feel familiar on exam day."],
        ["Target 60+, not just 50%.", "Aim for 60+ in every paper for distinction; 40 is the floor, not the goal."],
        ["Consistency beats intensity.", "There is no heroic day in this plan — there are a hundred ordinary ones, done."],
        ["One page per chapter.", "Your session recaps build the summary sheets you will use in the last week. Write them for your future self."]
    ]

    cfg  = {
        "id": pid, "title": C["title"], "short": C["short"],
        "bench": C["bench"], "benchLabel": C["bench_label"], "note": C["note"],
        "exemption": False,
        "subjects": subs,
        "papers": [{"code": p, "name": PAPERS[p][0], "date": PAPERS[p][2].isoformat(),
                    "subs": PAPERS[p][1], "dur": 3,
                    "time": "3 h + 15 min reading time, 100 marks"}
                   for p in C["papers"]],
        "blocks": [list(b) for b in C["blocks"]],
        "mocks": {str(n): [[d.isoformat(), ps] for d, ps in lst] for n, lst in C["mocks"].items()},
        "mockCycles": mock_cycles,
        "examEvening": exam_evening,
        "dayBefore": day_before,
        "finalPre": final_pre,
        "r1": "REVISION 1: re-read concept notes, re-solve ICSI study material illustrations, PYQs (last 4 attempts), RTP; 10 case-scenario MCQs",
        "r2": "REVISION 2: one-page summary/law provision sheet, MTP questions, timed MCQ drill, weak-area fix",
        "testDesc": "ICSI pattern: MCQs + application/problem questions from this week's chapters",
        "special": C["special"],
        "attempts": attempts,
        "presets": presets,
        "tiers": tiers,
        "levels": CS_LEVELS,
        "tips": CS_TIPS
    }
    json.dump({"cfg": cfg, "syl": syl, "days": days, "chapters": chap},
              open(f"plan_cs_{pid}.json", "w", encoding="utf-8"),
              ensure_ascii=False, separators=(",", ":"))


if __name__ == "__main__":
    for pid in sys.argv[1:] or ["g1", "g2", "both"]:
        C, subs, rows, EX = build(pid)
        p = workbook(pid, C, subs, rows, EX)
        export(pid, C, subs, rows)
        from collections import Counter
        hrs = Counter()
        for x in rows:
            for s in (x["s1"], x["s2"]):
                if x["phase"].startswith(("Phase", "Revision")): hrs[(x["phase"][:10], s[0])] += s[1]
        print(pid, p, len(rows), "days", sum(x["hours"] for x in rows), "h total")
