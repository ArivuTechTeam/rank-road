"""
One-time script: generates cs_executive_data.xlsx from cs_executive_data.py.
Run once to create the Excel. After that, edit the Excel directly — never edit
cs_executive_data.py again (it becomes a read-only snapshot).

    cd source
    python create_cs_excel.py
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

from cs_executive_data import CH, IMP, SUBJECTS, PAPERS

thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
CEN  = Alignment(horizontal="center", vertical="center", wrap_text=True)

def hdr_cell(ws, row, col, value, bg="1F4E3D", fg="FFFFFF", bold=True, size=10):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name="Arial", bold=bold, size=size, color=fg)
    c.fill      = PatternFill("solid", fgColor=bg)
    c.alignment = CEN
    c.border    = BORDER
    return c

def body_cell(ws, row, col, value, bg=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name="Arial", size=9)
    c.alignment = WRAP
    c.border    = BORDER
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    return c

PRIO_COLOR = {"High": "F4B084", "Medium": "FFE699", "Low": "E2EFDA"}
SUB_COLORS = {s: SUBJECTS[s][3] for s in SUBJECTS}

wb = Workbook()

# ─────────────────────────────────────────────────────────────────────────────
# Sheet 1: README
# ─────────────────────────────────────────────────────────────────────────────
ws = wb.active
ws.title = "README"
ws["A1"] = "CS Executive Syllabus Data — Source of Truth"
ws["A1"].font = Font(name="Arial", bold=True, size=14, color="1F4E3D")

instructions = [
    ("HOW TO EDIT THE SYLLABUS",),
    ("This file is the single source of truth for the CS Executive roadmap. "
     "Edit this file and re-run cs_build.py to regenerate the HTML timetable.",),
    ("",),
    ("Sheet: Papers",    "One row per paper. Edit exam dates here."),
    ("Sheet: Subjects",  "One row per subject/part. Edit colours here."),
    ("Sheet: Chapters",  "One row per chapter. Edit chapter names, marks, priority here."),
    ("Sheet: Units",     "One row per unit inside a chapter. Edit unit descriptions and study hours here."),
    ("",),
    ("RULES",),
    ("• Do NOT change the Subject Key (column A in Subjects) or Chapter Key (col A in Chapters) "
     "without also updating all references in Units sheet.",),
    ("• Priority must be exactly: High | Medium | Low (case-sensitive).",),
    ("• Study Hours in Units must be a number (decimals like 1.5 are fine).",),
    ("• The last unit of every chapter should be: PYQ + RTP/MTP practice",),
    ("• To add a chapter: add a row in Chapters, then add its units in Units.",),
    ("• To delete a chapter: delete from Chapters AND its units from Units.",),
    ("• After editing, run:   cd source   then   python cs_build.py",),
]
for i, row in enumerate(instructions, 3):
    if len(row) == 2:
        ws.cell(row=i, column=1, value=row[0]).font = Font(name="Arial", bold=True, size=10)
        ws.cell(row=i, column=2, value=row[1]).font = Font(name="Arial", size=10)
    else:
        c = ws.cell(row=i, column=1, value=row[0])
        if row[0] in ("HOW TO EDIT THE SYLLABUS", "RULES"):
            c.font = Font(name="Arial", bold=True, size=12, color="1F4E3D")
        else:
            c.font = Font(name="Arial", size=10)
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=4)
ws.column_dimensions["A"].width = 28
ws.column_dimensions["B"].width = 70

# ─────────────────────────────────────────────────────────────────────────────
# Sheet 2: Papers
# ─────────────────────────────────────────────────────────────────────────────
wp = wb.create_sheet("Papers")
headers = ["Paper Code", "Paper Name", "Group", "Marks", "Duration", "Exam Date (YYYY-MM-DD)"]
for col, h in enumerate(headers, 1):
    hdr_cell(wp, 1, col, h)

GROUP_MAP = {
    "JIGL": "Group 1", "CLP": "Group 1", "SBILL": "Group 1", "CAFM": "Group 1",
    "CMSL": "Group 2", "ECIPL": "Group 2", "TLP": "Group 2",
}
for row, (code, (name, subs, exam_date)) in enumerate(PAPERS.items(), 2):
    vals = [code, name, GROUP_MAP[code], 100, "3h + 15 min reading", exam_date.isoformat()]
    for col, v in enumerate(vals, 1):
        body_cell(wp, row, col, v, bg=SUB_COLORS.get(subs[0]))

for col, w in zip("ABCDEF", [12, 54, 10, 8, 20, 22]):
    wp.column_dimensions[col].width = w

# add data validation for exam date column
dv_date = DataValidation(type="textLength", operator="equal", formula1="10", allow_blank=False,
                         showErrorMessage=True, errorTitle="Wrong format",
                         error="Use YYYY-MM-DD format, e.g. 2027-06-02")
wp.add_data_validation(dv_date)
for row in range(2, 2 + len(PAPERS)):
    dv_date.add(wp.cell(row=row, column=6))

# ─────────────────────────────────────────────────────────────────────────────
# Sheet 3: Subjects
# ─────────────────────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("Subjects")
headers = ["Subject Key", "Subject Name", "Paper Label", "Hex Font Color", "Hex Fill Color"]
for col, h in enumerate(headers, 1):
    hdr_cell(ws2, 1, col, h)

for row, (code, (name, paper_label, font_hex, fill_hex)) in enumerate(SUBJECTS.items(), 2):
    vals = [code, name, paper_label, font_hex, fill_hex]
    for col, v in enumerate(vals, 1):
        c = body_cell(ws2, row, col, v)
    # preview the fill colour in col 5
    ws2.cell(row=row, column=5).fill = PatternFill("solid", fgColor=fill_hex)

for col, w in zip("ABCDE", [12, 46, 46, 16, 16]):
    ws2.column_dimensions[col].width = w

# ─────────────────────────────────────────────────────────────────────────────
# Sheet 4: Chapters
# ─────────────────────────────────────────────────────────────────────────────
wc = wb.create_sheet("Chapters")
headers = ["Chapter Key", "Subject Key", "Chapter No", "Chapter Name",
           "Approx Marks", "Priority", "Part (for split papers)"]
for col, h in enumerate(headers, 1):
    hdr_cell(wc, 1, col, h)

dv_prio = DataValidation(type="list", formula1='"High,Medium,Low"', allow_blank=False,
                         showErrorMessage=True, errorTitle="Invalid priority",
                         error="Must be High, Medium or Low")
wc.add_data_validation(dv_prio)

PART_MAP = {
    # CLP
    "CLP": {**{i: "Part I (60 marks)" for i in range(1, 12)},
            **{i: "Part II (40 marks)" for i in range(12, 18)}},
    # SBILL
    "SBILL": {**{i: "Part I (60 marks)" for i in range(1, 11)},
              **{i: "Part II (40 marks)" for i in range(11, 18)}},
    # CAFM
    "CAFM": {**{i: "Part I (60 marks)" for i in range(1, 9)},
             **{i: "Part II (40 marks)" for i in range(9, 15)}},
    # CMSL
    "CMSL": {**{i: "Part I (40 marks)" for i in range(1, 5)},
             **{i: "Part II (60 marks)" for i in range(5, 9)}},
    # ECIPL
    "ECIPL": {**{i: "Part I (60 marks)" for i in range(1, 7)},
              7: "Part II (40 marks)"},
    # TLP
    "TLP": {**{i: "Part I – Direct Tax (60 marks)" for i in range(1, 11)},
            **{i: "Part II – Indirect Tax (40 marks)" for i in range(11, 14)}},
}

row = 2
for sub_key, chapters in CH.items():
    for no, name, units in chapters:
        ch_key = f"{sub_key}-{no}"
        marks, prio = IMP[sub_key][no]
        part = PART_MAP.get(sub_key, {}).get(no, "")
        vals = [ch_key, sub_key, no, name, marks, prio, part]
        for col, v in enumerate(vals, 1):
            bg = SUB_COLORS.get(sub_key) if col in (1, 2, 4) else None
            if col == 6:
                bg = PRIO_COLOR[prio]
            body_cell(wc, row, col, v, bg=bg)
        dv_prio.add(wc.cell(row=row, column=6))
        row += 1

for col, w in zip("ABCDEFG", [14, 12, 10, 48, 14, 10, 24]):
    wc.column_dimensions[col].width = w
wc.freeze_panes = "D2"

# ─────────────────────────────────────────────────────────────────────────────
# Sheet 5: Units  (one row per unit)
# ─────────────────────────────────────────────────────────────────────────────
wu = wb.create_sheet("Units")
headers = ["Chapter Key", "Subject Key", "Chapter No", "Unit No",
           "Unit Description", "Study Hours"]
for col, h in enumerate(headers, 1):
    hdr_cell(wu, 1, col, h)

dv_hours = DataValidation(type="decimal", operator="greaterThan", formula1="0",
                          allow_blank=False, showErrorMessage=True,
                          errorTitle="Invalid hours", error="Must be a number > 0")
wu.add_data_validation(dv_hours)

row = 2
for sub_key, chapters in CH.items():
    for no, name, units in chapters:
        ch_key = f"{sub_key}-{no}"
        for unit_no, (desc, hours) in enumerate(units, 1):
            vals = [ch_key, sub_key, no, unit_no, desc, hours]
            for col, v in enumerate(vals, 1):
                bg = SUB_COLORS.get(sub_key) if col in (1, 2) else None
                body_cell(wu, row, col, v, bg=bg)
            dv_hours.add(wu.cell(row=row, column=6))
            row += 1

for col, w in zip("ABCDEF", [14, 12, 10, 8, 68, 12]):
    wu.column_dimensions[col].width = w
wu.freeze_panes = "E2"

# ─────────────────────────────────────────────────────────────────────────────
# Save
# ─────────────────────────────────────────────────────────────────────────────
OUT = os.path.join(HERE, "cs_executive_data.xlsx")
wb.save(OUT)
print(f"Created: {OUT}")
print(f"  Papers:   {len(PAPERS)}")
print(f"  Subjects: {len(SUBJECTS)}")
total_ch = sum(len(v) for v in CH.values())
total_u  = sum(len(u) for chapters in CH.values() for _, _, u in chapters)
print(f"  Chapters: {total_ch}")
print(f"  Units:    {total_u}")
