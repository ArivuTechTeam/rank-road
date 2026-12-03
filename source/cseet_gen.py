"""
CSEET planning engine.

Produces:
  plan_cseet.json    All 4 papers (single attempt, Feb 2027)

Data comes from cseet_data.xlsx via cseet_data_loader.py.

Usage:
    cd source
    python cseet_gen.py
"""
import sys, json, re, datetime as dt, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

from cseet_data_loader import SUBJECTS, PAPERS, CH, IMP

D = dt.date
P = "PYQ + practice"


def dr(a, b):
    d = a
    while d <= b:
        yield d; d += dt.timedelta(1)


# ──────────────────────────────────────────────────────────────────────────────
# Plan config — CSEET Feb 2027  (study start: 1 Oct 2026)
# 4 papers studied two-at-a-time (BC+FoA first, then EBE+BLM)
# ──────────────────────────────────────────────────────────────────────────────
PLAN = dict(
    title="CSEET February 2027",
    short="CSEET Feb 2027",
    file="CSEET_Feb2027_Timetable.xlsx",
    papers=["BC", "FoA", "EBE", "BLM"],
    blocks=[("BC", "FoA"), ("EBE", "BLM")],
    # hours = {month_num: (weekday_hrs, sunday_hrs)}
    hours={10: (6, 3), 11: (7, 3), 12: (8, 4), 1: (9, 4)},
    p1_end=D(2026, 12, 20),   buffer=D(2026, 12, 21),
    mocks={
        1: [(D(2026, 12, 22), ["BC"]),  (D(2026, 12, 23), ["FoA"]),
            (D(2026, 12, 24), ["EBE"]), (D(2026, 12, 26), ["BLM"])],
        2: [(D(2027,  1, 11), ["BC"]),  (D(2027,  1, 12), ["FoA"]),
            (D(2027,  1, 13), ["EBE"]), (D(2027,  1, 14), ["BLM"])],
        3: [(D(2027,  1, 25), ["BC"]),  (D(2027,  1, 26), ["FoA"]),
            (D(2027,  1, 27), ["EBE"]), (D(2027,  1, 28), ["BLM"])],
    },
    r1=(D(2026, 12, 27), D(2027,  1,  9)),
    r2=(D(2027,  1, 15), D(2027,  1, 23)),
    final={
        D(2027, 1, 29): [("BC",  5, "FINAL REVISION – BC: drafting formats, grammar rules, common errors; 20 practice questions"),
                         ("FoA", 5, "FINAL REVISION – FoA: accounting formats, adjustment entries, partnership/company accounts formulas; 20 practice numericals")],
        D(2027, 1, 30): [("EBE", 5, "FINAL REVISION – EBE: Part A key data (GDP, budget), Part B institution roles, CG framework; 20 MCQs"),
                         ("BLM", 5, "FINAL REVISION – BLM: Part A key sections (Contract, Companies, NI Act), Part B management concepts; 20 MCQs")],
        D(2027, 1, 31): [("BC",  8, "DAY BEFORE PAPER 1 – BC only: letter formats, one-word substitutions, drafting practice"),
                         ("Rest", 2, "Stop by 8 pm. Pack admit card. Sleep 8 h")],
        D(2027, 2,  2): [("FoA", 8, "DAY BEFORE PAPER 2 – FoA only: format for final accounts, BRS, partnership, company accounts"),
                         ("Rest", 2, "Stop by 8 pm")],
        D(2027, 2,  3): [("EBE", 8, "DAY BEFORE PAPER 3 – EBE only: Part A data, Part B institution list + CG summary"),
                         ("Rest", 2, "Stop by 8 pm")],
        # BLM exam is Day 4 (4 Feb) — no day-before slot needed as Day 3 is last study day
    },
    bench=60, bench_label="Pass + distinction zone (60+)",
    note="CSEET pass criteria: 40% in each paper AND 50% aggregate in one sitting. This plan targets 60+ per paper.",
    special=[
        ("FoA", "Numbers champion", "FoA Ch 5 – Final Accounts: every unit ticked", "FoA-5"),
        ("BLM", "Law expert",       "BLM Ch 3 – Law of Contracts: every unit ticked", "BLM-3"),
    ],
)

PAPER_TIME = "3 h (BC/FoA/EBE) or 2 h OMR (BLM), 100 marks"

PRIO = {"High": 1.25, "Medium": 1.0, "Low": 0.75}

TARGET = {"BC": 36, "FoA": 44, "EBE": 43, "BLM": 34}
RAW = {
    s: sum(h * PRIO[IMP[s][no][1]] for no, _, us in CH[s] for _, h in us)
    for s in CH
}
SW = {s: TARGET[s] / RAW[s] for s in CH}


def q(x): return round(x * 4) / 4


def build():
    C = PLAN
    subs = C["papers"]
    START = D(2026, 10, 1)
    EXAMS = {PAPERS[p][2]: p for p in C["papers"]}
    END = max(EXAMS)
    MOCKDAY = {d: (n, ps) for n, lst in C["mocks"].items() for d, ps in lst}
    FINAL = C["final"]

    def phase_of(d):
        if d <= C["p1_end"]:              return "Phase 1 – Study"
        if d == C["buffer"]:              return "Buffer / Prep for Mock 1"
        if d in MOCKDAY:                  return f"Mock Exam {MOCKDAY[d][0]}"
        if C["r1"][0] <= d <= C["r1"][1]: return "Revision 1"
        if C["r2"][0] <= d <= C["r2"][1]: return "Revision 2"
        if d in EXAMS:                    return "EXAM DAY"
        return "Final Revision"

    def planned(d):
        m = d.month if d.month in C["hours"] else max(C["hours"])
        wk, sun = C["hours"][m]
        if d in MOCKDAY or d in FINAL: return wk
        return sun if d.weekday() == 6 else wk

    def recap_h(d):
        if d in EXAMS:         return 0
        if d.weekday() == 6:   return 0.5
        return 0.5 if d.month in (10, 11) else 0.75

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
                nm = f"{name} [{IMP[s][no][1].upper()}]"
                if phase == 1:
                    for u, h in us:
                        lst.append({"label": f"{key} {nm} — {u}", "hours": h * wf(s, no), "key": key})
                elif phase == "R1":
                    lst.append({"label": f"{key} {nm} — REVISION 1: re-read notes, re-solve practice questions, PYQs (past 2 attempts); 10 practice questions", "hours": max(1, round(tot * .42 * 2) / 2), "key": key})
                else:
                    lst.append({"label": f"{key} {nm} — REVISION 2: one-page summary, quick-recall drill, weak-area fix", "hours": max(0.5, round(tot * .30 * 2) / 2), "key": key})
            out[s] = lst
        return out

    def alloc_block(U, days, a, b):
        solo = (a == b)
        avail = sum(h for _, h in days)
        need = sum(u["hours"] for s in ({a} if solo else (a, b)) for u in U[s])
        sc = avail * .965 / need if need else 1
        for s in ({a} if solo else (a, b)):
            for u in U[s]:
                u["rem"] = max(.25, q(u["hours"] * sc)); u["full"] = u["rem"]
        ptr = {a: 0} if solo else {a: 0, b: 0}
        rem = {s: sum(u["rem"] for u in U[s]) for s in ptr}
        plan, lastd = {}, {}
        for i, (d, hrs) in enumerate(days):
            left = len(days) - i
            if solo:
                tx, ks, lf = [], [], hrs
                while lf > .01 and ptr[a] < len(U[a]):
                    u = U[a][ptr[a]]; take = min(u["rem"], lf)
                    u["rem"] -= take; lf -= take; rem[a] -= take
                    tag = ""
                    if u["rem"] > .01:   tag = " (start)" if abs(take + u["rem"] - u["full"]) < .01 else " (contd.)"
                    elif abs(take - u["full"]) > .01: tag = " (finish)"
                    tx.append(f"{u['label']}{tag} [{take:g}h]"); ks.append(u["key"])
                    if u["rem"] <= .01: ptr[a] += 1
                if lf > .01: tx.append(f"{a}: buffer – practice questions / pending topics [{lf:g}h]")
                plan[d] = [[a, hrs, tx, ks], ["Rest", 0, ["(continue above or rest)"], []]]; lastd[a] = d
            else:
                fa, fb = rem[a] / left, rem[b] / left
                split = q(hrs * fa / (fa + fb)) if fa + fb > 0 else hrs / 2
                split = min(max(split, .5), hrs - .5)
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
                    if lf > .01: tx.append(f"{s}: buffer – practice questions / pending topics [{lf:g}h]")
                    ss.append([s, h, tx, ks]); lastd[s] = d
                plan[d] = ss
        for s in list(ptr):
            if s not in lastd: continue
            while ptr[s] < len(U[s]):
                u = U[s][ptr[s]]
                for x in plan[lastd[s]]:
                    if x[0] == s:
                        x[2].append(f"{u['label']} (carry-over) [{u['rem']:g}h]")
                        x[3].append(u["key"])
                ptr[s] += 1
        return {d: [(s, h, "\n".join(t), k) for s, h, t, k in ss] for d, ss in plan.items()}

    def allocate(U, days):
        def blk_subs(blk): return [blk[0]] if blk[0] == blk[1] else list(blk)
        need = [sum(u["hours"] for s in blk_subs(blk) for u in U[s]) for blk in C["blocks"]]
        tot = sum(h for _, h in days)
        plan = {}; start = 0; cum = 0; target = 0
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

    plan1 = allocate(units(1), sdays(START, C["p1_end"]))
    planr1 = allocate(units("R1"), sdays(*C["r1"]))
    planr2 = allocate(units("R2"), sdays(*C["r2"]))

    def week_keys(plan, sun):
        seen = []
        for k in range(6, 0, -1):
            for s, h, t, ks in plan.get(sun - dt.timedelta(k), []):
                for x in ks:
                    if x not in seen: seen.append(x)
        return seen

    SR = "\n↳ Last 15 min = SESSION RECAP: close the material, write this session's key points on your one-page summary sheet + 5 flashcards"

    rows = []
    mock_src = {1: "ICSI sample papers (CSEET Academics page) or ArivuPro full test", 2: "ICSI sample paper set 2 / ArivuPro mock", 3: "Latest ICSI guideline answers-based full test"}

    for d in dr(START, END):
        hrs = planned(d); ph = phase_of(d); rh = recap_h(d); keys = []
        s1 = s2 = ("", 0, "")
        src = plan1 if d in plan1 else planr1 if d in planr1 else planr2 if d in planr2 else None
        if src:
            ss = src[d]
            s1 = (ss[0][0], ss[0][1], ss[0][2] + SR); keys += ss[0][3]
            s2 = (ss[1][0], ss[1][1], ss[1][2] + SR); keys += ss[1][3]
        elif d.weekday() == 6 and d not in MOCKDAY and d not in EXAMS and d not in FINAL and d != C["buffer"]:
            pl = plan1 if d <= C["p1_end"] else planr1 if d <= C["r1"][1] else planr2
            ks = week_keys(pl, d); kt = ", ".join(ks).replace(":", "") or "chapters of this week"
            th = round((hrs - rh) * .5 * 2) / 2
            if d <= C["p1_end"]:
                s1 = ("Test",   th,          f"WEEKLY TEST (timed): {kt}\nMix of subjective and MCQ practice questions")
                s2 = ("Review", hrs - rh - th, "Self-evaluate → Error Log → clear this week's backlog\nWEEKLY RECAP (last 45 min): summaries of every chapter covered Mon–Sat; re-solve Error Log items; 15 min plan")
            else:
                s1 = ("Test",   th,          f"WEEKLY REVISION TEST (timed): {kt}\nMix of past CSEET questions")
                s2 = ("Review", hrs - rh - th, "Evaluate → update Error Log & summary sheets → close pending revision items\nWEEKLY RECAP (last 45 min): summaries; re-solve Error Log items; 15 min plan")
        elif d == C["buffer"]:
            s1 = ("All",  2, "Prepare for Mock 1: format sheets for BC/FoA, one-page concept sheets for EBE/BLM — open-book-free recall")
            s2 = ("Rest", hrs - rh - 2, "Light skim of Error Log; sleep early. Mock 1 starts tomorrow.")
        elif d in MOCKDAY:
            n, ps = MOCKDAY[d]
            p = ps[0]
            s1 = (p, 4, f"MOCK {n} – {PAPERS[p][0]} ({PAPER_TIME})\nSit at exam conditions. Source: {mock_src[n]}\nThen 1.5 h: mark against ICSI answers, fill Mock Tracker, log every lost mark in Error Log")
            lst = C["mocks"][n]; idx = [x[0] for x in lst].index(d)
            if idx < len(lst) - 1:
                nx = lst[idx + 1][1][0]
                s2 = (nx, hrs - rh - 4, f"Revise {PAPERS[nx][0]} for tomorrow's mock (summary sheets + Error Log)")
            else:
                s2 = ("All", hrs - rh - 4, f"Fix the weakest 3 topics found across Mock {n}")
        elif d in FINAL:
            a, b = FINAL[d]
            s1 = a; s2 = (b[0], b[1] - rh, b[2]); hrs = s1[1] + s2[1] + rh
        elif d in EXAMS:
            p = EXAMS[d]
            s1 = (p, 2, f"EXAM – {PAPERS[p][0]} ({PAPER_TIME}). Morning: 1 h light skim of summary sheets only; reach centre early")
            s2 = ("Rest", 0, "No study after the paper. Do not discuss answers."); hrs = 2
        rows.append({"date": d, "phase": ph, "hours": hrs, "s1": s1, "s2": s2, "keys": keys, "recap_h": rh})

    CHNAME = {f"{s} Ch {no}:": f"{s} Ch {no} {name}" for s in subs for no, name, _ in CH[s]}
    for i, r in enumerate(rows):
        if r["recap_h"] == 0: r["recap"] = "— (exam day: morning skim only)"; continue
        if i == 0: r["recap"] = "First day – no recap. Use 20 min to set up: Error Log notebook, one-page summary-sheet folder (one page per chapter), flashcard box"; continue
        pv = rows[i - 1]; pk = []
        for k in pv["keys"]:
            if k not in pk: pk.append(k)
        if pk:   r["recap"] = "MORNING RECAP (active recall, closed book) of yesterday: " + "; ".join(CHNAME.get(k, k) for k in pk) + " → write key points from memory, then check; re-do 2 flashcards you got wrong"
        elif pv["phase"].startswith("Mock"): r["recap"] = "MORNING RECAP: re-read yesterday's mock Error Log entries; 15 min summary sheet of TODAY's paper"
        elif pv["s1"][0] == "Test": r["recap"] = "MORNING RECAP: Sunday test corrections + last week's Error Log items (closed book, then check)"
        elif pv["phase"] == "EXAM DAY": r["recap"] = "MORNING RECAP: nothing from yesterday's exam – 20 min summary sheets of today's subject only"
        else: r["recap"] = "MORNING RECAP: yesterday's summary sheets + Error Log (closed book, then check)"

    return C, subs, rows, EXAMS


# ──────────────────────────────────────────────────────────────────────────────
# Excel workbook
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
    "BC":  ("Subjective, 3 h, 100 marks. 4 chapters. Essays, letters, comprehension, grammar.",
             "Grammar/vocabulary first (fastest marks), then correspondence drafting, then comprehension.",
             "Format letters correctly (date, subject, salutation, body, sign-off). One-word substitutions are free marks.",
             "Spelling errors in business letters; ignoring correspondence formats; running out of time on comprehension."),
    "FoA": ("Subjective, 3 h, 100 marks. 8 chapters. Numerical and theory.",
             "Final accounts numericals first (40–50 marks); then BRS, Depreciation, Company Accounts; theory last.",
             "Show every step in workings. Use proper T-accounts, ledger formats and balance-sheet format.",
             "Skipping steps in numericals; Partnership adjustment errors; not writing opening/closing journal entries."),
    "EBE": ("Subjective, 3 h, 100 marks. Part A Economics 50 + Part B Business Environment 50.",
             "Part A: data-based questions first (national income, budget terms). Part B: institutions and CG last.",
             "Write full forms of acronyms (GDP, NGRBC, etc.); use headings; quote specific bodies and their functions.",
             "Confusing similar acronyms (NDP vs NNP); vague institution descriptions; skipping CG questions."),
    "BLM": ("OMR, 2 h, 100 marks (no negative marking). Part A Business Laws 60 + Part B Management 40.",
             "Attempt every question — no negative marking. MCQ drill for speed (target: <72 seconds per question).",
             "Contract Act: cite correct section for each element. Management: use Fayol/Taylor by name.",
             "Leaving blanks (no negative marking so always guess); confusing LLP Act with Companies Act."),
}


def workbook(C, subs, rows, EXAMS):
    wb = Workbook()
    SF  = {s: PatternFill("solid", fgColor=SUBJECTS[s][3]) for s in SUBJECTS}
    FC  = {s: SUBJECTS[s][2] for s in SUBJECTS}
    OTH = {"Test": "FFF2CC", "Review": "FFF2CC", "Rest": "EDEDED", "All": "FFF2CC"}
    PHF = {"Mock Exam 1": "F8CBAD", "Mock Exam 2": "F8CBAD", "Mock Exam 3": "F8CBAD",
           "EXAM DAY": "FF9999", "Revision 1": "C6E0B4", "Revision 2": "A9D08E", "Final Revision": "FFD966"}
    ex_dates = sorted(EXAMS)

    ws = wb.active; ws.title = "Dashboard"
    ws["A1"] = f"{C['title']} | Day-wise Study Timetable (Oct 2026 – Feb 2027)"
    ws["A1"].font = F(True, 14, "1F4E3D")
    ws["A2"] = "ArivuPro Academy | ICSI Restructured CSEET (applicable from June 2026) | Verify exam dates at icsi.edu"
    ws["A2"].font = F(italic=True, color="595959")

    blocks_txt = " + ".join(SUBJECTS[s][0] for s in subs[:2]) + ", then " + " + ".join(SUBJECTS[s][0] for s in subs[2:])
    m = C["mocks"]; fr = lambda lst: f"{lst[0][0].strftime('%d %b')} – {lst[-1][0].strftime('%d %b')}"
    guide = [
        f"1. 'Daily Timetable' is the master sheet: every date from 1-Oct-2026 to {ex_dates[-1].strftime('%d-%b-%Y')} shows exactly 2 subjects, the chapter/unit to study and the hours for each. Subjects are taken TWO AT A TIME: {blocks_txt}.",
        "2. Each evening mark 'Done?' (Y/N) and enter 'Actual Hrs'. Dashboard and Chapter Master update automatically.",
        "3. Recap system: MORNING RECAP (first 20–30 min, closed-book recall of yesterday), SESSION RECAP (last 15 min of each session — summary sheet + flashcards), WEEKLY RECAP (Sunday, after the weekly test).",
        f"4. Three full mock cycles: Mock 1 ({fr(m[1])}), Mock 2 ({fr(m[2])}), Mock 3 ({fr(m[3])}). Enter scores in 'Mock & Test Tracker'.",
        f"5. Revision 1 ({C['r1'][0].strftime('%d %b')} – {C['r1'][1].strftime('%d %b')}) and Revision 2 ({C['r2'][0].strftime('%d %b')} – {C['r2'][1].strftime('%d %b')}). The day before each paper is for that paper only.",
        "6. " + C["note"],
        "7. Yellow cells are for the student to fill in. Everything else is calculated.",
        "8. IMPORTANT: If ICSI changes the exam dates, update cseet_data.xlsx (Papers sheet) and re-run python cseet_build.py.",
    ]
    for i, g in enumerate(guide):
        c = ws.cell(row=4 + i, column=1, value=g); c.font = F(); c.alignment = WRAP
        ws.merge_cells(start_row=4 + i, start_column=1, end_row=4 + i, end_column=10)
        ws.row_dimensions[4 + i].height = 42
    r = 13
    ws.cell(row=r, column=1, value="KEY INPUTS").font = F(True, 11); r += 1
    hdr(ws, r, ["Item", "Value", "Note"])
    inp = [(f"Exam date – {PAPERS[p][0]}", PAPERS[p][2], "Verify at icsi.edu") for p in C["papers"]]
    hh = C["hours"]
    inp += [
        ("Study hours – Oct–Nov (Mon–Sat / Sun)", f"{hh[10][0]} / {hh[10][1]}", "Sunday = weekly test + review + recap"),
        ("Study hours – Dec (Mon–Sat / Sun)",      f"{hh[12][0]} / {hh[12][1]}", ""),
        ("Study hours – Jan (Mon–Sat / Sun)",       f"{hh[1][0]} / {hh[1][1]}",  "Mock and final-revision days run at full hours"),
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
    leg = "Legend: " + " | ".join(f"{s} = {SUBJECTS[s][1]}" for s in subs if s in SUBJECTS) + " | PYQ = ICSI past CSEET papers."
    wt.cell(row=last + 2, column=1, value=leg).font = F(italic=True, size=9)
    wt.merge_cells(start_row=last + 2, start_column=1, end_row=last + 2, end_column=16)

    # Chapter Master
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
            mn = f'SUMPRODUCT(MIN({A}+({cond}*({PH}="Phase 1 – Study")=0)*100000))'
            wc.cell(row=rr, column=11, value=f'=IF({mn}>100000,"",{mn})').number_format = "DD-MMM"
            for col, phn in ((12, "Phase 1 – Study"), (13, "Revision 1"), (14, "Revision 2")):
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
        ("Pass criteria",     "40% in each paper AND 50% aggregate in one sitting. No exemption or carry-forward."),
        ("Target of this plan", C["bench_label"] + ". " + C["note"]),
        ("Mock benchmark",    f"Mock 1 ≥ 50%, Mock 2 ≥ 55%, Mock 3 ≥ {B}% aggregate; no paper below 45 in Mock 3."),
        ("CSEET exemption",   "Holders of ICSI Foundation certificate, CA/CMA Final, or a Bachelor's/PG degree may register for Executive directly without CSEET."),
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
        "1. Error Log: every mistake from study, tests and mocks, with the correct answer/approach. Re-read before every test.",
        "2. Recap discipline: morning recap → session recap → weekly recap. Skipping recaps is the most common reason October content is forgotten by January.",
        "3. One-page summary per chapter: key terms, definitions, formats, formula. Use only these for Revision 2 and the day-before skim.",
        "4. Accounting is learned by DOING numericals. Write out every format from memory, then compare.",
        "5. BLM is OMR with no negative marking — attempt EVERY question. Speed drill from Revision 1.",
        "6. Mocks at real exam conditions (no pausing). The hall should feel familiar on exam day.",
        "7. Backlog goes into Sunday review — never pushes Monday's plan or a mock date.",
        "8. Sleep 7–7.5 h. 4 papers in 4 days is a stamina event.",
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
# JSON export
# ──────────────────────────────────────────────────────────────────────────────
def export(C, subs, rows):
    KEYRE = re.compile(r"^([A-Z][a-zA-Z]+) Ch (\d+):")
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

    mock_cycles = []
    for n in sorted(C["mocks"].keys()):
        cycle = [ps for _, ps in C["mocks"][n]]
        mock_cycles.append(cycle)

    day_before = {}
    for d, sessions in C["final"].items():
        if len(sessions) == 2 and sessions[1][0] == "Rest":
            paper_code = sessions[0][0]
            day_before[paper_code] = [sessions[0][2], sessions[1][2]]

    day_before_dates = set()
    for d, sessions in C["final"].items():
        if len(sessions) == 2 and sessions[1][0] == "Rest":
            day_before_dates.add(d)
    final_pre = []
    for d in sorted(d for d in C["final"] if d not in day_before_dates):
        sessions = C["final"][d]
        final_pre.append([[s[0], s[1], s[2]] for s in sessions])

    exam_dates = {p: PAPERS[p][2].isoformat() for p in C["papers"]}
    import datetime as _dt
    def _shift(dates, months):
        out = {}
        for p, d in dates.items():
            dt = _dt.date.fromisoformat(d)
            m = dt.month + months
            y = dt.year + (m - 1) // 12
            m = (m - 1) % 12 + 1
            out[p] = _dt.date(y, m, dt.day).isoformat()
        return out
    aug27_dates = _shift(exam_dates, 6)
    feb28_dates = _shift(exam_dates, 12)
    attempts = [
        {
            "id": "feb27",
            "label": "February 2027",
            "confirmed": True,
            "defaultStart": "2026-10-01",
            "source": "ICSI Official CSEET Timetable – February 2027 Session",
            "restudy": [],
            "dates": exam_dates
        },
        {
            "id": "aug27",
            "label": "August 2027",
            "confirmed": False,
            "defaultStart": "2027-04-01",
            "source": "Estimated — verify at icsi.edu",
            "restudy": [],
            "dates": aug27_dates
        },
        {
            "id": "feb28",
            "label": "February 2028",
            "confirmed": False,
            "defaultStart": "2027-10-01",
            "source": "Estimated — verify at icsi.edu",
            "restudy": [],
            "dates": feb28_dates
        },
    ]

    presets = [
        {"id": "full",    "name": "Full-time (recommended)", "desc": "The standard ArivuPro CSEET plan"},
        {"id": "working", "name": "School / college student", "desc": "Shorter weekday sessions; more on weekends"}
    ]

    h = C["hours"]
    def tier_row(wk, sun): return [wk, wk, sun]
    tiers = {
        "full": {
            "far": tier_row(*h[10]),
            "3":   tier_row(*h[11]),
            "2":   tier_row(*h[12]),
            "1":   tier_row(*h[1])
        },
        "working": {
            "far": tier_row(4, h[10][1]),
            "3":   tier_row(5, h[11][1]),
            "2":   tier_row(6, h[12][1]),
            "1":   tier_row(7, h[1][1])
        }
    }

    CSEET_LEVELS = [[0,"Aspirant"],[150,"Foundation Builder"],[400,"Concept Setter"],[700,"Paper Cracker"],[1000,"Exam Ready"],[1300,"Pass Zone"],[1600,"Distinction Holder"]]
    CSEET_TIPS = [
        ["Format saves marks.", "In BC, the letter layout (date, subject, salutation, body, complimentary close) earns marks on its own. Practise the format until it's automatic."],
        ["Accounting is done on paper.", "FoA numericals require neat, step-by-step workings. Never skip a step — partial marks are awarded at every stage."],
        ["No blanks in BLM.", "BLM is OMR with no negative marking. Attempt every question, even if you must guess — a blank scores zero."],
        ["One-word substitutions are free marks.", "BC has 10–15 marks of one-word substitutions. Build a 200-word list and revise it every Sunday."],
        ["EBE loves acronyms.", "Write the full form at least once in every answer (GDP = Gross Domestic Product). Examiners mark correct usage."],
        ["Yesterday first.", "The morning recap costs 20 minutes and saves hours of re-reading in January. Recall before you re-read."],
        ["Error Log is your syllabus.", "From Revision 1, the mistakes you have already made are the most likely ones to appear on exam day."],
        ["Pass needs 40 AND 50%.", "CSEET: 40% in each paper AND 50% aggregate in one sitting — no carry-forward. Never ignore a paper you think is safe."],
        ["BLM speed is a skill.", "Target under 72 seconds per MCQ. Time your practice sets from Revision 1 onwards."],
        ["CG is worth 8–12 marks.", "EBE Ch 12 (Corporate Governance) is asked almost every CSEET. Fayol's principles and board roles are easiest to recall."],
        ["Sunday is a mirror.", "The weekly test shows what actually stuck. Score it honestly and fix the gap before Monday."],
        ["Buffer means catch-up.", "If a day slips, clear it in Sunday's review block — never push it onto Monday."],
        ["Sleep is study.", "Memory consolidates overnight. Seven to eight hours the night before revision is part of the plan."],
        ["Mocks are rehearsals.", "Sit every mock at the real time, full duration. The hall should feel familiar on exam day."],
        ["Small wins compound.", "Tick one task, then the next. A day at 80% is still a streak kept."],
        ["Key definitions on one page.", "Build a one-page glossary of legal terms for BLM Part A. Read it every morning in the final week."],
        ["Partnership adjustments are predictable.", "FoA Partnership questions almost always involve goodwill, capital ratios, or dissolution. Practise the standard formats."],
        ["Consistency beats intensity.", "There is no heroic day in this plan — there are a hundred ordinary ones, done."],
        ["Relate EBE to current affairs.", "EBE questions often link to recent Budget, RBI policy or WTO events. One newspaper scan per week keeps it real."],
        ["One page per chapter.", "Your session recaps build the summary sheets you will use in the last week. Write them for your future self."]
    ]

    cfg = {
        "id": "cseet", "title": C["title"], "short": C["short"],
        "bench": C["bench"], "benchLabel": C["bench_label"], "note": C["note"],
        "exemption": False,
        "subjects": subs,
        "papers": [{"code": p, "name": PAPERS[p][0], "date": PAPERS[p][2].isoformat(),
                    "subs": PAPERS[p][1], "dur": 3 if p != "BLM" else 2,
                    "time": "3 h subjective" if p != "BLM" else "2 h OMR (no negative marking)"}
                   for p in C["papers"]],
        "blocks": [list(b) for b in C["blocks"]],
        "mocks": {str(n): [[d.isoformat(), ps] for d, ps in lst] for n, lst in C["mocks"].items()},
        "mockCycles": mock_cycles,
        "examEvening": {},
        "dayBefore": day_before,
        "finalPre": final_pre,
        "r1": "REVISION 1: re-read notes, re-solve practice questions, PYQs from past 2 CSEET attempts; 10 questions per chapter",
        "r2": "REVISION 2: one-page summary, quick-recall drill, weak-area fix",
        "testDesc": "Mix of subjective and MCQ practice questions from this week's chapters",
        "special": C["special"],
        "attempts": attempts,
        "presets": presets,
        "tiers": tiers,
        "levels": CSEET_LEVELS,
        "tips": CSEET_TIPS
    }
    json.dump({"cfg": cfg, "syl": syl, "days": days, "chapters": chap},
              open("plan_cseet.json", "w", encoding="utf-8"),
              ensure_ascii=False, separators=(",", ":"))


if __name__ == "__main__":
    C, subs, rows, EX = build()
    p = workbook(C, subs, rows, EX)
    export(C, subs, rows)
    from collections import Counter
    hrs = Counter()
    for x in rows:
        for s in (x["s1"], x["s2"]):
            if x["phase"].startswith(("Phase", "Revision")): hrs[(x["phase"][:10], s[0])] += s[1]
    print("cseet", p, len(rows), "days", sum(x["hours"] for x in rows), "h total")
