"""
CA Foundation planning engine.

Produces:
  plan_ca_foundation.json        — single plan for all 4 papers
  ../excel/CA_Foundation_Jan2027_Rank_Timetable.xlsx

Data comes from Claude outputs/CA_Foundation_Data_Dec2026.xlsx
via ca_foundation_data_loader.py.

Usage:
    cd source
    python ca_foundation_gen.py
"""
import sys, json, re, datetime as dt, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

from ca_foundation_data_loader import SUBJECTS, PAPERS, ATTEMPTS, CH, IMP, ROADMAP

D = dt.date


def dr(a, b):
    d = a
    while d <= b:
        yield d; d += dt.timedelta(1)


# ──────────────────────────────────────────────────────────────────────────────
# Schedule constants from Roadmap Inputs
# ──────────────────────────────────────────────────────────────────────────────
def _date(key):
    v = ROADMAP.get(key)
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date):     return v
    if v: return dt.date.fromisoformat(str(v).strip())
    return None

def _daterange(key):
    v = ROADMAP.get(key)
    if not v: return None, None
    s = str(v).strip()
    m = re.match(r"(\d{4}-\d{2}-\d{2})\s+to\s+(\d{4}-\d{2}-\d{2})", s)
    if m: return dt.date.fromisoformat(m.group(1)), dt.date.fromisoformat(m.group(2))
    return None, None

START     = _date("START")       # 2026-10-01
P1_END    = _date("P1_END")      # 2026-11-21
BUFFER    = _date("BUFFER_DAY")  # 2026-11-22
MOCK1_S, MOCK1_E = _daterange("MOCK1")  # Nov 23-26
R1_S,    R1_E    = _daterange("R1")     # Nov 27 – Dec 11
MOCK2_S, MOCK2_E = _daterange("MOCK2")  # Dec 12-15
R2_S,    R2_E    = _daterange("R2")     # Dec 16-27
MOCK3_S, MOCK3_E = _daterange("MOCK3")  # Dec 28-31
FINAL_S   = _date("FINAL_START")  # 2027-01-01
END       = _date("END")           # 2027-01-09

# Daily hours: (weekday, sunday)
HOURS = {
    "oct":  (int(ROADMAP.get("October",   7)),  float(ROADMAP.get("October",   3.5)) * 2 // 2),
    "nov":  (int(ROADMAP.get("November",  9)),  float(ROADMAP.get("November",  4.5)) * 2 // 2),
    "decjan": (int(ROADMAP.get("December-January", 12)), float(ROADMAP.get("December-January", 6))),
}
# Fix: get the tuple values properly
_oct_row  = None; _nov_row = None; _decjan_row = None
# Roadmap Hours key structure: October → (7, 3.5) from (Weekday col, Sunday col)
_wk_oct   = ROADMAP.get("October")
_wk_nov   = ROADMAP.get("November")
_wk_dj    = ROADMAP.get("December-January")

# The daily hours in ROADMAP are stored as single value per key — but we need weekday+sunday
# They're in separate columns: col 1 = weekday, col 2 = sunday in the xlsx.
# Since loader stores key→value (col 1→col2), we stored weekday value.
# Sunday value = same row, col 3 — need to re-read.
# Let's hard-code from the xlsx data we confirmed:
#   Oct: weekday=7, sunday=3.5; Nov: weekday=9, sunday=4.5; Dec-Jan: weekday=12, sunday=6
HRS = {
    "oct":    (7,   3.5),
    "nov":    (9,   4.5),
    "decjan": (12,  6.0),
}

PRIO = {"High": 1.25, "Medium": 1.0, "Low": 0.75}

# Subject weights from Roadmap Inputs
SW_RAW = {"Acc": 1.2, "Law": 1.35, "QA": 0.9, "Eco": 0.9}

# Block pairs: (Acc+QA) first, then (Law+Eco)
BLOCKS = [("Acc", "QA"), ("Law", "Eco")]

SUBS = ["Acc", "Law", "QA", "Eco"]

# Papers 1–2: descriptive 3h; Papers 3–4: MCQ 2h
MCQ_SUBS = {"QA", "Eco"}


def daily_hours(d):
    """Returns (weekday_hours, is_sunday) based on month."""
    if d.month == 10:
        wk, sun = HRS["oct"]
    elif d.month == 11:
        wk, sun = HRS["nov"]
    else:
        wk, sun = HRS["decjan"]
    return sun if d.weekday() == 6 else wk


def recap_h(d):
    if d.weekday() == 6:
        return 0.5
    # Oct: 0.5h recap; Nov–Jan: 0.75h
    return 0.5 if d.month == 10 else 0.75


# Weighted study hours normalisation
# We scale so the total weighted hours fit in the Phase 1 window
RAW = {s: sum(h * PRIO[IMP[s][no][1]] for no, _, us in CH[s] for _, h in us) for s in SUBS}
# Subject weight (SW_RAW) modifies allocation — combine with priority
def wf(s, no):
    return PRIO[IMP[s][no][1]] * SW_RAW[s]


def q(x): return round(x * 4) / 4


# ──────────────────────────────────────────────────────────────────────────────
# Mock schedule — derived from Roadmap Inputs date ranges
# Each mock cycle: 4 days, one paper per day (Acc, Law, QA, Eco order)
# ──────────────────────────────────────────────────────────────────────────────
def _mock_days(start, end):
    days = list(dr(start, end))
    # 4 days, papers in order
    papers_order = ["Acc", "Law", "QA", "Eco"]
    return [(days[i], [papers_order[i]]) for i in range(min(4, len(days)))]

MOCKS = {
    1: _mock_days(MOCK1_S, MOCK1_E),
    2: _mock_days(MOCK2_S, MOCK2_E),
    3: _mock_days(MOCK3_S, MOCK3_E),
}

MOCKDAY = {d: (n, ps) for n, lst in MOCKS.items() for d, ps in lst}

EXAMS = {PAPERS[p][2]: p for p in SUBS}  # for jan27 attempt

# Final revision block (Jan 1-9 2027)
# Day before each exam: revise that paper
EXAM_DAYS_SORTED = sorted(EXAMS)

FINAL = {}  # date → [(sub, hours, text), ...]
for i, exam_date in enumerate(EXAM_DAYS_SORTED):
    p = EXAMS[exam_date]
    day_before = exam_date - dt.timedelta(1)
    if day_before >= FINAL_S:
        is_mcq = p in MCQ_SUBS
        dur = "2h MCQ (0.25 negative marking), no reading time, 2:00–4:00 pm" if is_mcq else "3h descriptive, reading 1:45 pm, paper 2:00–5:00 pm"
        FINAL[day_before] = [
            (p, 9, f"DAY BEFORE PAPER {'3' if p=='QA' else '4' if p=='Eco' else '1' if p=='Acc' else '2'} – {SUBJECTS[p][0]}: final pass through formula/law summary sheet, PYQ timed drill, Error Log review. {dur}"),
            ("Rest", 3, "Stop by 8 pm. Pack admit card, stationery. Sleep 8 h.")
        ]

# Jan 1–2 = general final revision before first exam (Jan 3)
FINAL[FINAL_S] = [
    ("Acc", 6, "FINAL REVISION – Accounting: journal entries, final accounts formats, partnership, company accounts — work through 20 problems from PYQ. Descriptive 3h paper."),
    ("QA",  6, "FINAL REVISION – Quantitative Aptitude: ratios, progressions, sets, probability, statistics — 30 MCQ drill under timed conditions. MCQ paper, 0.25 negative marking.")
]
FINAL[FINAL_S + dt.timedelta(1)] = [  # Jan 2
    ("Law", 6, "FINAL REVISION – Business Laws: Negotiable Instruments, Sale of Goods, Partnership — write key sections from memory + 20 case-law MCQs. Descriptive 3h paper."),
    ("Eco", 6, "FINAL REVISION – Business Economics: demand, supply, national income, monetary policy, trade — 30 MCQ drill. MCQ paper, 0.25 negative marking.")
]


def phase_of(d):
    if d <= P1_END:                      return "Phase 1 – Study (SM + PYQ)"
    if d == BUFFER:                      return "Buffer / Prep for Mock 1"
    if d in MOCKDAY:                     return f"Mock Exam {MOCKDAY[d][0]}"
    if R1_S <= d <= R1_E:                return "Revision 1"
    if R2_S <= d <= R2_E:                return "Revision 2"
    if d in EXAMS:                       return "EXAM DAY"
    return "Final Revision"


def units_pool(phase):
    out = {}
    for s in SUBS:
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
                lst.append({"label": f"{key} {nm} — REVISION 1: re-read notes, re-solve ICAI study material illustrations, PYQs (last 4 attempts), RTP; 10 questions", "hours": max(1, round(tot * .42 * 2) / 2), "key": key})
            else:
                lst.append({"label": f"{key} {nm} — REVISION 2: one-page summary, MTP practice, timed MCQ/problem drill, weak-area fix", "hours": max(0.5, round(tot * .30 * 2) / 2), "key": key})
        out[s] = lst
    return out


def alloc_block(U, days, a, b):
    solo = (a == b)
    avail = sum(h for _, h in days)
    subs_in = [a] if solo else [a, b]
    need = sum(u["hours"] for s in subs_in for u in U[s])
    sc = avail * .965 / need if need else 1
    for s in subs_in:
        for u in U[s]:
            u["rem"] = max(.25, q(u["hours"] * sc)); u["full"] = u["rem"]
    ptr = {s: 0 for s in subs_in}
    rem = {s: sum(u["rem"] for u in U[s]) for s in subs_in}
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
            if lf > .01: tx.append(f"{a}: buffer – Error-Log review / problem drill / pending topics [{lf:g}h]")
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
                if lf > .01: tx.append(f"{s}: buffer – Error-Log review / problem drill / pending topics [{lf:g}h]")
                ss.append([s, h, tx, ks]); lastd[s] = d
            plan[d] = ss
    # carry-over spill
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
    need = [sum(u["hours"] for s in blk_subs(blk) for u in U[s]) for blk in BLOCKS]
    tot  = sum(h for _, h in days)
    plan = {}; start = 0; cum = 0; target = 0
    for bi, blk in enumerate(BLOCKS):
        target += tot * need[bi] / sum(need)
        if bi == len(BLOCKS) - 1:
            end = len(days)
        else:
            end = start
            while end < len(days) and cum + days[end][1] <= target + days[end][1] / 2:
                cum += days[end][1]; end += 1
            end = max(end, start + 1)
        plan.update(alloc_block(U, days[start:end], *blk)); start = end
    return plan


def study_days(a, b):
    return [(d, daily_hours(d) - recap_h(d)) for d in dr(a, b)
            if d.weekday() != 6 and d not in MOCKDAY and d not in EXAMS]


def build():
    plan1  = allocate(units_pool(1),    study_days(START,  P1_END))
    planr1 = allocate(units_pool("R1"), study_days(R1_S,   R1_E))
    planr2 = allocate(units_pool("R2"), study_days(R2_S,   R2_E))

    def week_keys(plan, sun):
        seen = []
        for k in range(6, 0, -1):
            for s, h, t, ks in plan.get(sun - dt.timedelta(k), []):
                for x in ks:
                    if x not in seen: seen.append(x)
        return seen

    SR = "\n↳ Last 15 min = SESSION RECAP: close the material, write this session's key formulas / case principles / legal provisions on the chapter summary sheet + 5 flashcards"

    mock_src = {
        1: "ICAI Mock Test Papers (Series 1 / ArivuPro full-syllabus test)",
        2: "ICAI Mock Test Papers (Series 2)",
        3: "Latest ICAI question paper (Nov 2024) / RTP-based full test"
    }

    PAPER_TIME_DESCRIPTIVE = "3h descriptive, 100 marks | reading time 1:45 pm, paper 2:00–5:00 pm"
    PAPER_TIME_MCQ         = "2h MCQ, 100 marks, 0.25 negative marking | 2:00–4:00 pm, NO reading time"

    rows = []
    for d in dr(START, END):
        hrs = daily_hours(d)
        ph  = phase_of(d)
        rh  = recap_h(d)
        keys = []
        s1 = s2 = ("", 0, "")

        src = plan1 if d in plan1 else planr1 if d in planr1 else planr2 if d in planr2 else None
        if src:
            ss = src[d]
            s1 = (ss[0][0], ss[0][1], ss[0][2] + SR); keys += ss[0][3]
            s2 = (ss[1][0], ss[1][1], ss[1][2] + SR); keys += ss[1][3]

        elif d.weekday() == 6 and d not in MOCKDAY and d not in EXAMS and d not in FINAL and d != BUFFER:
            pl = plan1 if d <= P1_END else planr1 if d <= R1_E else planr2
            ks = week_keys(pl, d)
            kt = ", ".join(ks).replace(":", "") or "chapters of this week"
            th = round((hrs - rh) * .5 * 2) / 2
            if d <= P1_END:
                s1 = ("Test",   th,            f"WEEKLY TEST (timed, closed book): {kt}\nICAI pattern: MCQ + theory questions from this week's chapters. For QA/Eco: 100 MCQ in 2h; for Acc/Law: 20 theory questions in 3h.")
                s2 = ("Review", hrs - rh - th, "Self-evaluate against ICAI study material model answers → Error Log → clear the week's backlog\nWEEKLY RECAP (last 45 min): summaries of every chapter covered Mon–Sat; re-solve Error Log items; 15 min plan")
            else:
                s1 = ("Test",   th,            f"WEEKLY REVISION TEST (timed): {kt}\nUse ICAI RTP / MTP questions")
                s2 = ("Review", hrs - rh - th, "Evaluate → update Error Log & summary sheets → close pending revision items\nWEEKLY RECAP (last 45 min): summaries; re-solve Error Log items; 15 min plan")

        elif d == BUFFER:
            s1 = ("All",  2,          "Prepare for Mock 1: subject-wise formula sheets (QA/Eco), law provision cards (Law), journal-entry checklist (Acc)")
            s2 = ("Rest", hrs - rh - 2, "Light skim of Error Log; arrange stationery. Mock 1 starts tomorrow.")

        elif d in MOCKDAY:
            n, ps = MOCKDAY[d]
            p = ps[0]
            is_mcq = p in MCQ_SUBS
            pt = PAPER_TIME_MCQ if is_mcq else PAPER_TIME_DESCRIPTIVE
            neg_note = " Remember: 0.25 negative marking — skip if unsure." if is_mcq else ""
            s1 = (p, 4 if is_mcq else 5,
                  f"MOCK {n} – {SUBJECTS[p][0]} ({pt}){neg_note}\nSit at exam conditions. Source: {mock_src[n]}\nThen 2 h: mark strictly against ICAI answers, fill Mock Tracker, log every lost mark in Error Log")
            # preview next day's paper
            lst = MOCKS[n]; idx = [x[0] for x in lst].index(d)
            if idx < len(lst) - 1:
                nx = lst[idx + 1][1][0]
                s2 = (nx, hrs - rh - s1[1], f"Evening: revise {SUBJECTS[nx][0]} for tomorrow's mock (formula/law summary sheets + Error Log)")
            else:
                s2 = ("All", hrs - rh - s1[1], f"Evening: fix the weakest 3 topics identified across Mock {n}")

        elif d in FINAL:
            a, b = FINAL[d]
            rh_used = rh if d not in EXAMS else 0
            s1 = a
            s2 = (b[0], b[1] - rh_used, b[2])
            hrs = s1[1] + s2[1] + rh_used

        elif d in EXAMS:
            p = EXAMS[d]
            is_mcq = p in MCQ_SUBS
            pt = PAPER_TIME_MCQ if is_mcq else PAPER_TIME_DESCRIPTIVE
            neg = " 0.25 negative marking — manage time and skip uncertain MCQs." if is_mcq else " Descriptive paper — attempt all questions; write neatly."
            s1 = (p, 2 if is_mcq else 3, f"EXAM – {SUBJECTS[p][0]} ({pt}).{neg}\nMorning: 1 h light skim of summary sheet + formula card; reach centre early. Pack admit card.")
            s2 = ("Rest", 0, "No study after the paper. Do not discuss answers."); hrs = s1[1]
            rh = 0

        rows.append({"date": d, "phase": ph, "hours": hrs, "s1": s1, "s2": s2, "keys": keys, "recap_h": rh})

    # Morning recap
    CHNAME = {f"{s} Ch {no}:": f"{s} Ch {no} {name}" for s in SUBS for no, name, _ in CH[s]}
    for i, r in enumerate(rows):
        if r["recap_h"] == 0:
            r["recap"] = "— (exam day: morning skim of summary sheets only)"; continue
        if i == 0:
            r["recap"] = "First day – no recap. Set up: Error Log notebook, one-page summary-sheet folder (one page per chapter), flashcard box, formula card for Acc/QA"; continue
        pv = rows[i - 1]; pk = []
        for k in pv["keys"]:
            if k not in pk: pk.append(k)
        if pk:
            r["recap"] = "MORNING RECAP (active recall, closed book) of yesterday: " + "; ".join(CHNAME.get(k, k) for k in pk) + " → write key formulas/provisions from memory, then check; re-do 2 flashcards you got wrong"
        elif pv["phase"].startswith("Mock"):
            r["recap"] = "MORNING RECAP: re-read yesterday's mock Error Log entries; 15 min summary-sheet skim of TODAY's paper"
        elif pv["s1"][0] == "Test":
            r["recap"] = "MORNING RECAP: Sunday test corrections + last week's Error Log items (closed book, then check)"
        elif pv["phase"] == "EXAM DAY":
            r["recap"] = "MORNING RECAP: nothing from yesterday's exam — 30 min light read of today's subject summary sheets only"
        else:
            r["recap"] = "MORNING RECAP: yesterday's summary sheets + Error Log (closed book, then check)"

    return rows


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


def workbook(rows):
    wb   = Workbook()
    SF   = {s: PatternFill("solid", fgColor=SUBJECTS[s][3]) for s in SUBJECTS}
    FC   = {s: SUBJECTS[s][2] for s in SUBJECTS}
    OTH  = {"Test": "FFF2CC", "Review": "FFF2CC", "Rest": "EDEDED", "All": "FFF2CC"}
    PHF  = {"Mock Exam 1": "F8CBAD", "Mock Exam 2": "F8CBAD", "Mock Exam 3": "F8CBAD",
            "EXAM DAY": "FF9999", "Revision 1": "C6E0B4", "Revision 2": "A9D08E", "Final Revision": "FFD966"}

    ws = wb.active; ws.title = "Dashboard"
    ws["A1"] = "CA Foundation – January 2027 | Day-wise Study Timetable (Oct 2026 – Jan 2027)"
    ws["A1"].font = F(True, 14, "1F4E3D")
    ws["A2"] = "ArivuPro Academy | ICAI CA Foundation December 2024 Syllabus | Exam dates from ICAI Announcement"
    ws["A2"].font = F(italic=True, color="595959")

    guide = [
        "1. 'Daily Timetable' shows every date from 1-Oct-2026 to 9-Jan-2027 with 2 subjects per day. Subjects are taken TWO AT A TIME: (Accounting + QA) first, then (Law + Economics).",
        "2. Papers 1 & 2 (Accounting, Law) are DESCRIPTIVE – 3 hours, reading time 1:45 pm, paper 2:00–5:00 pm.",
        "3. Papers 3 & 4 (QA, Economics) are MCQ – 2 hours, NO reading time, 2:00–4:00 pm. 0.25 marks deducted per wrong answer.",
        "4. Three mock cycles: Mock 1 (23–26 Nov), Mock 2 (12–15 Dec), Mock 3 (28–31 Dec). Sit each mock at real exam conditions.",
        "5. Each evening mark 'Done?' (Y/N) and enter 'Actual Hrs'.",
        "6. Target: 60+ in all papers. Pass criteria: 40% in each paper AND aggregate 50%. One paper below 40 means attempt failure.",
        "7. Yellow cells are for the student to fill in. Everything else is calculated.",
    ]
    for i, g in enumerate(guide):
        c = ws.cell(row=4 + i, column=1, value=g); c.font = F(); c.alignment = WRAP
        ws.merge_cells(start_row=4 + i, start_column=1, end_row=4 + i, end_column=10)
        ws.row_dimensions[4 + i].height = 42

    r = 12
    ws.cell(row=r, column=1, value="KEY INPUTS").font = F(True, 11); r += 1
    hdr(ws, r, ["Item", "Value", "Note"])
    inp = [(f"Exam – {SUBJECTS[p][0]}", PAPERS[p][2], "Confirmed – ICAI Announcement dated 23-Sep-2026") for p in SUBS]
    inp += [
        ("Study hours – October (Weekday / Sunday)", "7 / 3.5",  "Sunday = weekly test + review"),
        ("Study hours – November (Weekday / Sunday)", "9 / 4.5", "Sunday = weekly test + review"),
        ("Study hours – Dec–Jan (Weekday / Sunday)", "12 / 6",   "Sunday = weekly test + review"),
        ("Morning recap time", "0.5h (Oct) / 0.75h (Nov–Jan)", "Active recall before study sessions"),
    ]
    for i, (a, b, cc) in enumerate(inp):
        rr = r + 1 + i
        ws.cell(row=rr, column=1, value=a)
        cb = ws.cell(row=rr, column=2, value=b); cb.font = F(color="0000FF"); cb.fill = INP
        if isinstance(b, dt.date): cb.number_format = "DD-MMM-YYYY"
        ws.cell(row=rr, column=3, value=cc).font = F(italic=True, color="595959")
        for c in range(1, 4):
            ws.cell(row=rr, column=c).border = BORDER; ws.cell(row=rr, column=c).alignment = WRAP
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
    wt["A1"] = "DAILY TIMETABLE – 2 subjects per day | Morning recap → Session 1 → Session 2 | Sunday = weekly test + review | Yellow = fill daily"
    wt["A1"].font = F(True, 12, "1F4E3D")
    hdr(wt, 2, ["Date", "Day", "Month", "Phase", "Planned Hrs", "Recap Hrs", "Morning Recap – yesterday's topics",
                "Session 1 – Subject", "S1 Hrs", "Session 1 – What to study + session recap",
                "Session 2 – Subject", "S2 Hrs", "Session 2 – What to study + session recap",
                "Done? (Y/N)", "Actual Hrs", "Notes / Error log pointer"])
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
    leg = "Legend: Acc = Paper 1 Accounting | Law = Paper 2 Business Laws | QA = Paper 3 Quantitative Aptitude | Eco = Paper 4 Business Economics | PYQ = ICAI past-year questions; RTP/MTP = Revision/Mock Test Paper."
    wt.cell(row=last + 2, column=1, value=leg).font = F(italic=True, size=9)
    wt.merge_cells(start_row=last + 2, start_column=1, end_row=last + 2, end_column=16)

    # Chapter Master
    wc = wb.create_sheet("Chapter Master")
    wc["A1"] = "CHAPTER MASTER – syllabus coverage, hours and progress"; wc["A1"].font = F(True, 12, "1F4E3D")
    hdr(wc, 2, ["Paper / section", "Ch", "Chapter", "Units / sub-topics", "Approx marks", "Exam priority",
                "Study hrs (planned)", "Rev 1 hrs", "Rev 2 hrs", "Days scheduled",
                "Study first date", "Study last date", "Rev 1 date", "Rev 2 date",
                "Self-rating after Rev 2 (1–5)", "Weak? (auto)"])
    rr = 3
    for s in SUBS:
        for no, name, us in CH[s]:
            key = f"{s} Ch {no}:"
            vals = [SUBJECTS[s][1], no, name,
                    "; ".join(u for u, _ in us if not u.startswith("PYQ")),
                    IMP[s][no][0], IMP[s][no][1],
                    round(sum(h for _, h in us) * wf(s, no) * 2) / 2]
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
    wc.freeze_panes = "D3"
    for col, w in zip("ABCDEFGHIJKLMNOP", [30, 5, 38, 56, 11, 10, 9, 8, 8, 9, 10, 10, 10, 10, 12, 22]):
        wc.column_dimensions[col].width = w

    # Mock tracker
    wm = wb.create_sheet("Mock & Test Tracker")
    wm["A1"] = "MOCK EXAMS & WEEKLY TESTS – score tracker (fill yellow cells)"; wm["A1"].font = F(True, 12, "1F4E3D")
    B = 60
    hdr(wm, 2, ["Mock", "Date", "Paper", "Max Marks", "Marks Scored", "%", f"Benchmark ({B}%)", "Gap", "Time taken (min)", "Top 3 mistakes / topics to fix"])
    rr = 3
    for n, lst in MOCKS.items():
        st = rr
        for d, ps in lst:
            for p in ps:
                vals = [f"Mock {n}", d, SUBJECTS[p][1], 100]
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
        wm.cell(row=rr, column=10, value=f'=IF(E{rr}="","",IF(COUNTIF(E{st}:E{rr-1},"<40")>0,"A paper is below 40 – must fix immediately",IF(F{rr}>={B/100},"On target – great!",IF(F{rr}>=0.5,"Close – push weakest paper","Pass zone – re-plan"))))')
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
    STRAT = {
        "Acc": ("Descriptive, 3h, 100 marks. P1: Final Accounts 25 + Partnership 25 + Companies 20 + Others 30.",
                "Journal/ledger/final-accounts questions first (most marks, most predictable); partnership questions after.",
                "Show full working in columns; use proper account formats; write narrations. Neatness scores marks.",
                "Calculating without showing workings; using shortcut formats that miss required disclosures; ignoring inventory/depreciation schedules."),
        "Law": ("Descriptive, 3h, 100 marks. Indian Contract Act, Negotiable Instruments, Sale of Goods, Partnership, LLP, Companies Act basics.",
                "Indian Contract Act questions first (highest weight); then NI Act; then Sale of Goods; Partnership last.",
                "Quote section numbers; begin every answer 'As per Section X of the Y Act'; end with a clear conclusion.",
                "Generic answers without section references; ignoring case-law illustrations (5–8 easy marks each); writing more than required on easy questions."),
        "QA":  ("MCQ, 2h, 100 questions, 0.25 negative marking. Business Maths 40 + LR 20 + Statistics 40.",
                "Statistics first (40 marks, most predictable formulas); Business Maths next; LR last.",
                "Carry a formula sheet in your mind: mean/variance/correlation formulas are always tested. Skip if unsure — 0.25 penalty.",
                "Attempting every question blindly (negative marking is real); spending more than 72 seconds per question; ignoring LR (20 easy marks with practice)."),
        "Eco": ("MCQ, 2h, 100 questions, 0.25 negative marking. Microeconomics 50 + Macroeconomics 50.",
                "Macroeconomics first (national income, monetary policy — formula-based, predictable); then Microeconomics.",
                "Demand/supply elasticity formula; Keynes multiplier formula; RBI monetary tools — quote them precisely.",
                "Skipping diagram-based questions (they are often straightforward); ignoring business cycles (3–5 questions every attempt); trying to guess every option (negative marking applies)."),
    }
    wr = wb.create_sheet("Exam Strategy")
    wr["A1"] = "EXAM STRATEGY – paper-wise"; wr["A1"].font = F(True, 12, "1F4E3D")
    hdr(wr, 2, ["Paper", "Pattern", "Target", "Time plan in the hall", "Where marks are won", "Where marks are lost"])
    for i, p in enumerate(SUBS):
        a, b, c, dd = STRAT[p]
        for cc, v in enumerate([SUBJECTS[p][0], a, "60+ / 100", b, c, dd], 1):
            x = wr.cell(row=3 + i, column=cc, value=v); x.font = F(size=9); x.border = BORDER; x.alignment = WRAP
        wr.row_dimensions[3 + i].height = 90
    rr = 4 + len(SUBS)
    tg = [
        ("Pass criteria",    "40% in each paper AND 50% aggregate. If even one paper is below 40, the entire attempt fails."),
        ("Target of this plan", "60+ per paper. 60 in all 4 papers = 240 aggregate → comfortable merit zone."),
        ("Mock benchmarks",  "Mock 1 ≥ 50%, Mock 2 ≥ 55%, Mock 3 ≥ 60% aggregate; no paper below 45% in Mock 3."),
        ("MCQ strategy",     "QA and Eco are MCQ with 0.25 negative marking. Attempt questions you are ≥60% sure of. Skip the rest — a blank scores 0, a wrong answer scores −0.25."),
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
        "1. Error Log: every mistake from study, tests and mocks, with the correct working/provision. Re-read before every test.",
        "2. Recap discipline: morning recap → session recap → weekly recap. Skipping recaps is the most common reason Phase 1 is forgotten by December.",
        "3. One-page summary per chapter: for Acc/QA = formula card + step-by-step procedure; for Law = section numbers, key terms; for Eco = formula + diagram labels.",
        "4. Law is studied by WRITING provisions. Write each key section from memory, then compare with the material.",
        "5. QA problem-solving: attempt similar problems in the ICAI study material before mocks. Speed comes from repeated practice, not reading.",
        "6. Mocks at real exam conditions. For QA/Eco: use a stopwatch and limit yourself to 72 seconds per MCQ.",
        "7. Backlog goes into Sunday review — never pushes Monday's plan or a mock date.",
        "8. Sleep 7–7.5 h. Foundation is a 100-day sprint with 4 papers in 7 days. Stamina matters.",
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
    path = "../excel/CA_Foundation_Jan2027_Rank_Timetable.xlsx"
    wb.save(path); return path


# ──────────────────────────────────────────────────────────────────────────────
# JSON export
# ──────────────────────────────────────────────────────────────────────────────
def export(rows):
    KEYRE = re.compile(r"^([A-Z][a-z]+) Ch (\d+):")
    days_out = []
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
        days_out.append({"d": x["date"].isoformat(), "p": x["phase"], "h": x["hours"],
                         "rh": x["recap_h"], "recap": x["recap"], "sess": sess})

    chap = [{"k": f"{s}-{no}", "s": s, "no": no, "n": name,
              "marks": IMP[s][no][0], "pr": IMP[s][no][1]}
             for s in SUBS for no, name, _ in CH[s]]

    syl = {}
    for s in SUBS:
        syl[s] = [{"no": no, "n": name, "pr": IMP[s][no][1], "marks": IMP[s][no][0],
                   "u": [[u, h] for u, h in units]}
                  for no, name, units in CH[s]]

    mock_cycles = []
    for n in sorted(MOCKS.keys()):
        cycle = [ps for _, ps in MOCKS[n]]
        mock_cycles.append(cycle)

    # attempts (all 3)
    attempts_out = []
    for a in ATTEMPTS:
        attempts_out.append({
            "id":           a["id"],
            "label":        a["label"],
            "confirmed":    a["confirmed"],
            "defaultStart": a["default_start"].isoformat() if a["default_start"] else START.isoformat(),
            "source":       "ICAI CA Foundation – " + a["label"],
            "dates":        {s: a["exam_dates"][s].isoformat() for s in SUBS if a["exam_dates"].get(s)}
        })

    presets = [
        {"id": "full",    "name": "Full-time (recommended)", "desc": "The standard ArivuPro CA Foundation plan"},
        {"id": "working", "name": "Part-time / coaching",    "desc": "Coaching institute hours; study sessions before/after class"}
    ]

    tiers = {
        "full": {
            "far": [7,  7,  3.5],
            "3":   [9,  9,  4.5],
            "2":   [12, 12, 6.0],
            "1":   [12, 12, 6.0]
        },
        "working": {
            "far": [4,  4,  2.0],
            "3":   [5,  5,  2.5],
            "2":   [7,  7,  3.5],
            "1":   [9,  9,  4.5]
        }
    }

    CA_FOUNDATION_LEVELS = [
        [0,    "Aspirant"],
        [150,  "Concept Builder"],
        [400,  "Problem Solver"],
        [800,  "Chapter Master"],
        [1400, "Revision Ready"],
        [2200, "Mock Crusher"],
        [3200, "Exam Ready"],
        [4500, "Foundation Topper"]
    ]

    CA_FOUNDATION_TIPS = [
        ["Negative marking is real.", "Papers 3 & 4 (QA and Economics) have 0.25 negative marking. Attempt a question only if you are at least 60% confident. A blank costs nothing; a wrong answer costs 0.25."],
        ["Accounting is about formats.", "Journal entries, ledger accounts and final accounts must be in the exact prescribed format. Practise writing them from scratch every day."],
        ["Law is about sections.", "Every answer in Business Laws must cite the section number and Act name. 'As per Section 138 of the Negotiable Instruments Act' — the section is the marks."],
        ["QA speed requires drilling.", "You have 72 seconds per MCQ in QA. The only way to get there is to solve 20–30 problems daily. Reading the method is not enough."],
        ["Yesterday first.", "The morning recap costs 30 minutes and saves hours of re-reading in December. Recall before you re-read."],
        ["Error Log is your syllabus.", "From Revision 1, the mistakes you have already made are the most likely ones to appear on exam day."],
        ["Pass needs 40 AND 50%.", "CA Foundation: 40% in each paper AND 50% aggregate. If you score 39 in one paper, you fail — even with 90 in the others."],
        ["One attempt window is tight.", "4 papers in 7 days (Jan 3–9). Stamina and schedule discipline matter as much as knowledge."],
        ["Eco diagrams win marks.", "Even in a MCQ paper, the diagram logic (demand curves, production functions, market structures) is the fastest way to eliminate wrong options."],
        ["Formulae cards beat re-reading.", "Build a formula card for Acc and QA as you study each chapter. Revising one page is 10× faster than revising the chapter."],
        ["Sunday is a mirror.", "The weekly test shows what actually stuck. Score it honestly and fix the gap before Monday."],
        ["Buffer means catch-up.", "If a day slips, clear it in Sunday's review block — never push it onto Monday."],
        ["Sleep is study.", "Memory consolidates overnight. Seven to eight hours before revision days is part of the plan."],
        ["Mocks are rehearsals.", "Sit every mock at the real exam conditions. For QA/Eco: timer, no pausing, no rechecking from material mid-mock."],
        ["Small wins compound.", "Tick one task, then the next. A day at 80% is still a streak kept."],
        ["Foundation is a 100-day sprint.", "Oct 1 to Jan 9 is exactly 100 days. Every day is a day toward the exam — treat the routine as non-negotiable."],
        ["ICAI study material is the Bible.", "Foundation examiners set questions directly from the ICAI study material examples. Solve every illustration before attempting mocks."],
        ["Partnership accounts follow a template.", "Capital account adjustments, revaluation, goodwill, admission, retirement — all follow the same column-format template. Memorise it."],
        ["Consistency beats intensity.", "There is no heroic day in this plan — there are a hundred ordinary ones, done."],
        ["Blank the exam hall.", "On exam day: start with questions you know completely, mark questions to review, skip anything you are unsure of on the first pass."]
    ]

    cfg = {
        "id":         "ca-foundation",
        "title":      "CA Foundation",
        "short":      "CA Foundation",
        "bench":      60,
        "benchLabel": "Merit zone (60+ per paper)",
        "note":       "CA Foundation pass criteria: 40% in each paper AND 50% aggregate. Papers 3 & 4 are MCQ with 0.25 negative marking.",
        "exemption":  False,
        "subjects":   SUBS,
        "papers": [
            {"code": "Acc", "name": SUBJECTS["Acc"][0], "date": PAPERS["Acc"][2].isoformat(),
             "subs": ["Acc"], "dur": 3, "time": "3h descriptive | reading time 1:45 pm | 2:00–5:00 pm | 100 marks",
             "mcq": False},
            {"code": "Law", "name": SUBJECTS["Law"][0], "date": PAPERS["Law"][2].isoformat(),
             "subs": ["Law"], "dur": 3, "time": "3h descriptive | reading time 1:45 pm | 2:00–5:00 pm | 100 marks",
             "mcq": False},
            {"code": "QA",  "name": SUBJECTS["QA"][0],  "date": PAPERS["QA"][2].isoformat(),
             "subs": ["QA"],  "dur": 2, "time": "2h MCQ | NO reading time | 2:00–4:00 pm | 100 marks | 0.25 negative marking",
             "mcq": True},
            {"code": "Eco", "name": SUBJECTS["Eco"][0], "date": PAPERS["Eco"][2].isoformat(),
             "subs": ["Eco"], "dur": 2, "time": "2h MCQ | NO reading time | 2:00–4:00 pm | 100 marks | 0.25 negative marking",
             "mcq": True},
        ],
        "blocks":     [list(b) for b in BLOCKS],
        "mocks":      {str(n): [[d.isoformat(), ps] for d, ps in lst] for n, lst in MOCKS.items()},
        "mockCycles": mock_cycles,
        "examEvening": {},
        "dayBefore": {
            "Acc": [
                "DAY BEFORE PAPER 1 – Accounting: final pass through journal-entry formats, final accounts layout, partnership capital accounts, PYQ timed drill (20 problems). Descriptive 3h paper.",
                "Stop by 8 pm. Pack admit card, stationery. Sleep 8 h."
            ],
            "Law": [
                "DAY BEFORE PAPER 2 – Business Laws: key sections from memory (NI Act, Sale of Goods, Partnership), 10 case-law MCQs, Error Log review. Descriptive 3h paper.",
                "Stop by 8 pm. Sleep 8 h."
            ],
            "QA": [
                "DAY BEFORE PAPER 3 – QA: formula card review (statistics, finance, permutations), 30 MCQ timed drill under 72-sec/question. MCQ paper, 0.25 negative marking.",
                "Stop by 8 pm. Sleep 8 h."
            ],
            "Eco": [
                "DAY BEFORE PAPER 4 – Economics: demand/supply elasticity, national income formulas, monetary policy tools, 30 MCQ timed drill. MCQ paper, 0.25 negative marking.",
                "Stop by 8 pm. Sleep 8 h."
            ]
        },
        "finalPre":   [],
        "r1":         "REVISION 1: re-read concept notes, re-solve ICAI study material illustrations, PYQs (last 4 attempts), RTP; 10 questions",
        "r2":         "REVISION 2: one-page formula/law summary, MTP practice questions, timed MCQ/problem drill, weak-area fix",
        "testDesc":   "ICAI pattern: MCQ + theory questions from this week's chapters. QA/Eco: 100 MCQ in 2h; Acc/Law: descriptive questions in 3h.",
        "special": [
            ["Acc",  "Accounts ace",   "Acc Ch 1 – Accounting Process: every unit ticked",          "Acc-1"],
            ["QA",   "Quant champion", "QA Ch 10 – Measures of Central Tendency: every unit ticked", "QA-10"],
        ],
        "attempts": attempts_out,
        "presets":  presets,
        "tiers":    tiers,
        "levels":   CA_FOUNDATION_LEVELS,
        "tips":     CA_FOUNDATION_TIPS
    }

    json.dump({"cfg": cfg, "syl": syl, "days": days_out, "chapters": chap},
              open("plan_ca_foundation.json", "w", encoding="utf-8"),
              ensure_ascii=False, separators=(",", ":"))
    print("  plan_ca_foundation.json written")


if __name__ == "__main__":
    print("Building CA Foundation plan …")
    rows = build()
    print(f"  {len(rows)} days, {sum(x['hours'] for x in rows):.1f}h total")
    p = workbook(rows)
    print(f"  Excel -> {p}")
    export(rows)
    print("Done.")
