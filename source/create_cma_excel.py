"""
One-time script: builds cma_data.xlsx (all CMA India papers) from the syllabus data files.
After this, edit cma_data.xlsx directly (single source of truth) and re-run cma_build.py.

    cd source
    python create_cma_excel.py
"""
import os, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

from cma_syl_fnd_inter import FND, INTER
from cma_syl_final import FINAL

ALL = FND + INTER + FINAL
D = dt.date

# June 2027 base exam dates (ICMAI has not published June 2027 yet: pattern of June 2025 / June 2026 / Dec 2026)
EXAM = {
    "FBLC": D(2027, 6, 14), "FFCA": D(2027, 6, 14), "FBMS": D(2027, 6, 14), "FBEM": D(2027, 6, 14),
    "BLE": D(2027, 6, 11), "FA": D(2027, 6, 13), "DITX": D(2027, 6, 15), "COSA": D(2027, 6, 17),
    "OMSM": D(2027, 6, 12), "CAA": D(2027, 6, 14), "FMDA": D(2027, 6, 16), "MA": D(2027, 6, 18),
    "CEL": D(2027, 6, 11), "SFM": D(2027, 6, 13), "DIT": D(2027, 6, 15), "SCM": D(2027, 6, 17),
    "CMAD": D(2027, 6, 12), "CFR": D(2027, 6, 14), "ITLP": D(2027, 6, 16),
    "SPMBV": D(2027, 6, 18), "RMBI": D(2027, 6, 18), "ENTS": D(2027, 6, 18),
}
DURATION = {"Foundation": "2 h per session (2 papers per session, 50 MCQs each)", "Intermediate": "3 h", "Final": "3 h"}

# font, fill pairs rotated inside each level
PALETTE = [("1F4E3D", "E2F0D9"), ("7F3F00", "FCE4D6"), ("0B5563", "D9F0F2"), ("5B2C6F", "E4DFEC"),
           ("7A1F1F", "F8DADA"), ("1F3A6B", "DCE6F5"), ("5C5C00", "F4F2C8"), ("3D3D3D", "E7E7E7")]

thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
CEN = Alignment(horizontal="center", vertical="center", wrap_text=True)


def hdr(ws, row, hs):
    for c, h in enumerate(hs, 1):
        x = ws.cell(row=row, column=c, value=h)
        x.font = Font(name="Arial", bold=True, size=10, color="FFFFFF")
        x.fill = PatternFill("solid", fgColor="1F4E3D"); x.alignment = CEN; x.border = BORDER


def body(ws, row, vals, bg=None):
    for c, v in enumerate(vals, 1):
        x = ws.cell(row=row, column=c, value=v)
        x.font = Font(name="Arial", size=9); x.alignment = WRAP; x.border = BORDER
        if bg: x.fill = PatternFill("solid", fgColor=bg)


def weight(w):
    est = str(w).startswith("~")
    return float(str(w).lstrip("~")), est


def fmt(x):
    return f"{x:g}"


def hours_for(w, n):
    """Planning estimate: module time grows with ICMAI weight; 15% reserved for PYQ/RTP/MTP practice."""
    H = 2.5 + 0.9 * w
    per = max(0.5, round(H * 0.85 / n * 2) / 2)
    return per, max(1.0, round(H * 0.15 * 2) / 2)


def priority(w, mx):
    r = w / mx
    if r >= 0.7 or w >= 15: return "High"
    if r >= 0.35 or w >= 8: return "Medium"
    return "Low"


wb = Workbook()
ws = wb.active; ws.title = "README"
ws["A1"] = "CMA India Syllabus Data — Source of Truth (Foundation, Intermediate, Final)"
ws["A1"].font = Font(name="Arial", bold=True, size=14, color="1F4E3D")
lines = [
    "Source: ICMAI Syllabus 2022 — Curriculum 2022 and ICMAI Study Material contents (icmai.in), checked Dec 2026. Module numbers and weights follow ICMAI; 'Chapter' on the page = ICMAI 'Module'.",
    "Edit this file and re-run  python cma_build.py  to regenerate every CMA page. Do not edit the generated HTML.",
    "",
    "Sheet Papers — one row per paper. 'Exam Date' is the BASE (June 2027) date; the Dec 2027 and June 2028 attempts are derived in cma_gen.py. Foundation papers 1–4 sit on one day (P1+P2 10:00–12:00, P3+P4 14:00–16:00).",
    "Sheet Subjects — colours.   Sheet Chapters — ICMAI modules. 'Approx Marks' = module weight as % of 100 marks. A '~' means ICMAI gives one weight for several modules or none, and ArivuPro split it (estimate).",
    "Sheet Units — topics. 'Source' = ICMAI (sub-heading printed by ICMAI) or ArivuPro (ICMAI lists the module with no sub-headings; ArivuPro broke it into study units). Study hours are planning estimates for faculty to verify.",
    "",
    "OPEN ITEMS TO CONFIRM WITH ICMAI / FACULTY",
    "1. June 2027 exam dates are not yet published by ICMAI. Dates used: Inter/Final 11–18 Jun 2027, Foundation 14 Jun 2027 (same calendar dates as June 2025 and June 2026). Dec 2027 and June 2028 are estimates.",
    "2. Income-tax Act, 2025 (effective 1 Apr 2026): for Dec 2026 ICMAI applies the Finance Act 2025 (old Act). No ICMAI notice found yet for June 2027. Affects DITX (Inter P7 Sec A) and DIT (Final P15). ICAI applies the new Act from May 2027.",
    "3. Study hours, priority (High/Medium/Low) and estimated module weights are ArivuPro planning values, not ICMAI figures.",
    "4. Paper 8 is coded COSA (not CA) to avoid clashing with other codes on the site.",
    "5. Final Paper 20 is an elective: 20A SPMBV, 20B RMBI or 20C ENTS (one to be chosen). Each elective has its own page variant.",
]
for i, t in enumerate(lines):
    c = ws.cell(row=3 + i, column=1, value=t); c.font = Font(name="Arial", size=10, bold=(t.startswith("OPEN"))); c.alignment = WRAP
    ws.row_dimensions[3 + i].height = 30 if t else 8
ws.column_dimensions["A"].width = 150

wp = wb.create_sheet("Papers")
hdr(wp, 1, ["Paper Code", "Paper Name", "Group", "Marks", "Duration", "Exam Date (YYYY-MM-DD)", "Paper No", "Level", "Section Weights"])
wsu = wb.create_sheet("Subjects")
hdr(wsu, 1, ["Subject Key", "Subject Name", "Paper Label", "Hex Font Color", "Hex Fill Color"])
wc = wb.create_sheet("Chapters")
hdr(wc, 1, ["Chapter Key", "Subject Key", "Chapter No", "Chapter Name", "Approx Marks", "Priority", "Part (for split papers)", "Weight Source"])
wu = wb.create_sheet("Units")
hdr(wu, 1, ["Chapter Key", "Subject Key", "Chapter No", "Unit No", "Unit Description", "Study Hours", "Source"])

pr = sr = cr = ur = 2
idx_in_level = {}
for p in ALL:
    code = p["code"]
    i = idx_in_level.get(p["level"], 0); idx_in_level[p["level"]] = i + 1
    f, fill = PALETTE[i % len(PALETTE)]
    body(wp, pr, [code, f"Paper {p['no']} – {p['name']}", p["group"], 100, DURATION[p["level"]],
                  EXAM[code].isoformat(), str(p["no"]), p["level"], p["sections"]]); pr += 1
    body(wsu, sr, [code, p["name"], f"Paper {p['no']} – {code}", f, fill], fill); sr += 1
    mx = max(weight(m[2])[0] for m in p["mods"])
    for no, name, w, topics in p["mods"]:
        wv, est = weight(w)
        key = f"{code}-{no}"
        body(wc, cr, [key, code, no, name, ("~" if est else "") + fmt(wv), priority(wv, mx), None,
                      "ArivuPro estimate" if est else "ICMAI"]); cr += 1
        per, pyq = hours_for(wv, len(topics))
        for u, t in enumerate(topics, 1):
            src = "ArivuPro" if t.startswith("*") else "ICMAI"
            body(wu, ur, [key, code, no, u, t.lstrip("*"), per, src]); ur += 1
        body(wu, ur, [key, code, no, len(topics) + 1, "PYQ + RTP/MTP practice", pyq, "ArivuPro"]); ur += 1

for w, widths in ((wp, [10, 58, 18, 8, 34, 22, 9, 13, 90]), (wsu, [12, 56, 20, 14, 14]),
                  (wc, [12, 12, 10, 62, 13, 10, 18, 18]), (wu, [12, 12, 10, 8, 110, 11, 11])):
    for i, x in enumerate(widths):
        w.column_dimensions[chr(65 + i)].width = x
    w.freeze_panes = "A2"

dv = DataValidation(type="list", formula1='"High,Medium,Low"', allow_blank=False)
wc.add_data_validation(dv); dv.add(f"F2:F{cr}")

wb.save("cma_data.xlsx")
print("cma_data.xlsx:", len(ALL), "papers,", cr - 2, "modules,", ur - 2, "unit rows")
