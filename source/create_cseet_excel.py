"""
Creates cseet_data.xlsx — the data source for the CSEET roadmap generator.

CSEET (Restructured, from June 2026):
  Paper 1 – Business Communication (BC)        100 marks, 3h subjective
  Paper 2 – Fundamentals of Accounting (FoA)   100 marks, 3h subjective
  Paper 3 – Economic & Business Environment (EBE) 100 marks, 3h subjective
  Paper 4 – Business Laws & Management (BLM)   100 marks, 2h OMR (no negative marking)

Attempt: February 2027  (1–4 Feb 2027)
"""
import os, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
OUT  = os.path.join(HERE, "cseet_data.xlsx")

thin   = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR    = PatternFill("solid", fgColor="1F4E3D")
WRAP   = Alignment(wrap_text=True, vertical="top")

def hdr_row(ws, row, cols):
    for c, v in enumerate(cols, 1):
        x = ws.cell(row=row, column=c, value=v)
        x.font = Font(name="Arial", bold=True, size=10, color="FFFFFF")
        x.fill = HDR; x.alignment = WRAP; x.border = BORDER
    ws.row_dimensions[row].height = 20

def cell(ws, r, c, v, bold=False):
    x = ws.cell(row=r, column=c, value=v)
    x.font = Font(name="Arial", bold=bold, size=9)
    x.border = BORDER; x.alignment = WRAP
    return x

# ─── DATA ────────────────────────────────────────────────────────────────────

SUBJECTS = [
    # (code, name, paper_label, font_hex, fill_hex)
    ("BC",  "Business Communication",           "Paper 1 – BC",  "1F4E3D", "E2F0D9"),
    ("FoA", "Fundamentals of Accounting",        "Paper 2 – FoA", "1F3864", "DCE6F1"),
    ("EBE", "Economic and Business Environment", "Paper 3 – EBE", "7F3F00", "FCE4D6"),
    ("BLM", "Business Laws and Management",      "Paper 4 – BLM", "0B5563", "D9F0F2"),
]

PAPERS = [
    # (code, name, group, marks, duration, exam_date)
    ("BC",  "Paper 1 – Business Communication",           "Day 1", 100, "3h subjective",   "2027-02-01"),
    ("FoA", "Paper 2 – Fundamentals of Accounting",        "Day 2", 100, "3h subjective",   "2027-02-02"),
    ("EBE", "Paper 3 – Economic and Business Environment", "Day 3", 100, "3h subjective",   "2027-02-03"),
    ("BLM", "Paper 4 – Business Laws and Management",      "Day 4", 100, "2h OMR no-neg",   "2027-02-04"),
]

# (chapter_key, subject_key, ch_no, ch_name, marks, priority, part)
# marks follow ICSI paper weightage estimates for CSEET
CHAPTERS = [
    # Paper 1 – BC (100 marks, 4 chapters)
    ("BC-1",  "BC",  1, "Essentials of Good English",    "25–30", "High",   None),
    ("BC-2",  "BC",  2, "Communication",                 "30–35", "High",   None),
    ("BC-3",  "BC",  3, "Business Correspondence",       "25–30", "High",   None),
    ("BC-4",  "BC",  4, "Common Business Terminologies", "10–15", "Medium", None),

    # Paper 2 – FoA (100 marks, 8 chapters)
    ("FoA-1", "FoA", 1, "Basic Concepts and Principles",          "10–15", "Medium", None),
    ("FoA-2", "FoA", 2, "Accounting Process",                     "15–20", "High",   None),
    ("FoA-3", "FoA", 3, "Bank Reconciliation Statement",          "8–12",  "Medium", None),
    ("FoA-4", "FoA", 4, "Depreciation and Amortization",          "8–12",  "Medium", None),
    ("FoA-5", "FoA", 5, "Final Accounts of Sole Proprietorship",  "15–20", "High",   None),
    ("FoA-6", "FoA", 6, "Partnership and LLP Accounts",           "15–20", "High",   None),
    ("FoA-7", "FoA", 7, "Introduction to Company Accounts",       "10–15", "Medium", None),
    ("FoA-8", "FoA", 8, "Non-Profit Organizations",               "8–12",  "Low",    None),

    # Paper 3 – EBE (100 marks — Part A Economics 50, Part B Business 50)
    ("EBE-1",  "EBE",  1, "Demand, Supply and Market Forms",       "10–12", "High",   "Part A"),
    ("EBE-2",  "EBE",  2, "National Income Accounting",            "8–10",  "High",   "Part A"),
    ("EBE-3",  "EBE",  3, "Indian Union Budget",                   "8–10",  "Medium", "Part A"),
    ("EBE-4",  "EBE",  4, "Indian Financial Markets",              "8–12",  "High",   "Part A"),
    ("EBE-5",  "EBE",  5, "Indian Economy",                        "8–10",  "Medium", "Part A"),
    ("EBE-6",  "EBE",  6, "Entrepreneurship Scenario",             "6–8",   "Low",    "Part B"),
    ("EBE-7",  "EBE",  7, "Business Environment",                  "8–12",  "High",   "Part B"),
    ("EBE-8",  "EBE",  8, "Key Government Institutions",           "8–10",  "Medium", "Part B"),
    ("EBE-9",  "EBE",  9, "Global Environment",                    "6–8",   "Low",    "Part B"),
    ("EBE-10", "EBE", 10, "Environmental Governance",              "6–8",   "Low",    "Part B"),
    ("EBE-11", "EBE", 11, "AI and Business Environment",           "5–8",   "Medium", "Part B"),
    ("EBE-12", "EBE", 12, "Elements of Corporate Governance",      "8–12",  "High",   "Part B"),

    # Paper 4 – BLM (100 marks — Part A Business Laws 60, Part B Management 40)
    ("BLM-1",  "BLM",  1, "Introduction to Law",         "5–8",   "Low",    "Part A"),
    ("BLM-2",  "BLM",  2, "Elements of Company Law",     "8–12",  "High",   "Part A"),
    ("BLM-3",  "BLM",  3, "Law of Contracts",            "10–15", "High",   "Part A"),
    ("BLM-4",  "BLM",  4, "Partnership and LLP",         "8–12",  "Medium", "Part A"),
    ("BLM-5",  "BLM",  5, "Sale of Goods",               "8–10",  "Medium", "Part A"),
    ("BLM-6",  "BLM",  6, "Negotiable Instruments",      "8–10",  "Medium", "Part A"),
    ("BLM-7",  "BLM",  7, "Introduction to Management",  "8–12",  "High",   "Part B"),
    ("BLM-8",  "BLM",  8, "Functions of Management",     "10–15", "High",   "Part B"),
    ("BLM-9",  "BLM",  9, "Principles and Modern Approaches", "8–10", "Medium", "Part B"),
    ("BLM-10", "BLM", 10, "Management Knowledge for CS", "5–8",   "Low",    "Part B"),
]

# (chapter_key, subject_key, ch_no, unit_no, description, hours)
# Hours calibrated so total per subject ~40–55h (CSEET = 4 months from Oct 2026)
UNITS = [
    # BC-1  Essentials of Good English
    ("BC-1",  "BC",  1, 1, "Grammar & usage: parts of speech, voice, articles, tenses, prefix/suffix, punctuation", 3.0),
    ("BC-1",  "BC",  1, 2, "Vocabulary: synonyms, antonyms, one-word substitution, homophones, idioms, proverbs", 2.5),
    ("BC-1",  "BC",  1, 3, "Common errors, para jumbles, sentence completion/correction, comprehension", 2.5),
    ("BC-1",  "BC",  1, 4, "PYQ + practice exercises", 2.0),

    # BC-2  Communication
    ("BC-2",  "BC",  2, 1, "Concept, significance, principles, process; means (written, oral, visual)", 2.5),
    ("BC-2",  "BC",  2, 2, "Networks, digital mediums, listening skills, barriers, etiquettes", 2.0),
    ("BC-2",  "BC",  2, 3, "Public relations, social media, intercultural, legal aspects (data privacy, defamation)", 2.0),
    ("BC-2",  "BC",  2, 4, "High technology (AI, chatbot, blogs), business attire, workplace hierarchy", 1.5),
    ("BC-2",  "BC",  2, 5, "PYQ + practice correspondence", 2.0),

    # BC-3  Business Correspondence
    ("BC-3",  "BC",  3, 1, "Business letters: positive, negative, persuasive messages; structure and format", 2.5),
    ("BC-3",  "BC",  3, 2, "Reports and inter/intra-departmental communication: orders, circulars, memo, notes, MIS", 2.0),
    ("BC-3",  "BC",  3, 3, "Email: features, etiquettes, elements, e-correspondence; web and intranet", 2.0),
    ("BC-3",  "BC",  3, 4, "Notice, agenda, minutes, ATR — drafting and format", 2.5),
    ("BC-3",  "BC",  3, 5, "PYQ + practice drafting", 2.0),

    # BC-4  Common Business Terminologies
    ("BC-4",  "BC",  4, 1, "Financial terms under laws and regulations (100+ key terms)", 2.0),
    ("BC-4",  "BC",  4, 2, "Non-financial terms under laws and regulations", 1.5),
    ("BC-4",  "BC",  4, 3, "PYQ + revision drill", 1.5),

    # FoA-1
    ("FoA-1", "FoA", 1, 1, "Meaning, scope, concepts, principles, policies, measurement discipline, estimates, fundamental assumptions", 3.0),
    ("FoA-1", "FoA", 1, 2, "PYQ + revision", 1.0),

    # FoA-2
    ("FoA-2", "FoA", 2, 1, "Book-keeping, double entry system, debit & credit rules; recording transactions", 2.5),
    ("FoA-2", "FoA", 2, 2, "Journals, subsidiary books, cash books", 2.5),
    ("FoA-2", "FoA", 2, 3, "Ledgers, trial balance, rectification of errors", 2.0),
    ("FoA-2", "FoA", 2, 4, "PYQ + practice problems", 2.0),

    # FoA-3
    ("FoA-3", "FoA", 3, 1, "Meaning, causes of difference, need, preparation of BRS", 2.0),
    ("FoA-3", "FoA", 3, 2, "PYQ + practice problems", 1.5),

    # FoA-4
    ("FoA-4", "FoA", 4, 1, "Meaning, methods (SLM & WDV), treatment, change in method", 2.0),
    ("FoA-4", "FoA", 4, 2, "PYQ + practice numericals", 1.5),

    # FoA-5
    ("FoA-5", "FoA", 5, 1, "Trading account, P&L account, balance sheet", 2.5),
    ("FoA-5", "FoA", 5, 2, "Year-end adjustments: closing stock, depreciation, outstanding/prepaid, bad debts", 2.5),
    ("FoA-5", "FoA", 5, 3, "PYQ + practice problems", 2.0),

    # FoA-6
    ("FoA-6", "FoA", 6, 1, "Goodwill — nature, factors, valuation methods, treatment in accounts", 2.0),
    ("FoA-6", "FoA", 6, 2, "Final accounts, admission, change in profit-sharing ratio", 2.0),
    ("FoA-6", "FoA", 6, 3, "Retirement, death, dissolution of partnership; LLP accounts basics", 2.5),
    ("FoA-6", "FoA", 6, 4, "PYQ + practice problems", 2.0),

    # FoA-7
    ("FoA-7", "FoA", 7, 1, "Issue of shares and debentures, forfeiture, re-issue", 2.0),
    ("FoA-7", "FoA", 7, 2, "Redemption of preference shares, redemption of debentures", 2.0),
    ("FoA-7", "FoA", 7, 3, "PYQ + practice problems", 1.5),

    # FoA-8
    ("FoA-8", "FoA", 8, 1, "Receipts & payments account, income & expenditure account, differences, balance sheet", 2.0),
    ("FoA-8", "FoA", 8, 2, "PYQ + revision", 1.5),

    # EBE-1
    ("EBE-1",  "EBE",  1, 1, "Demand and supply, equilibrium price, elasticity; change vs expansion/contraction of demand", 2.5),
    ("EBE-1",  "EBE",  1, 2, "Market forms: monopoly, duopoly, oligopoly, perfect and monopolistic competition", 2.0),
    ("EBE-1",  "EBE",  1, 3, "PYQ + revision", 1.5),

    # EBE-2
    ("EBE-2",  "EBE",  2, 1, "Meaning and methods of national income; GNP, GDP, NNP, NDP, domestic, private, personal, disposable income", 2.5),
    ("EBE-2",  "EBE",  2, 2, "Real and per-capita income; PYQ + revision", 1.5),

    # EBE-3
    ("EBE-3",  "EBE",  3, 1, "Union Budget terminologies, revenue vs capital budget, components", 2.0),
    ("EBE-3",  "EBE",  3, 2, "Fiscal deficit and its components; PYQ + revision", 1.5),

    # EBE-4
    ("EBE-4",  "EBE",  4, 1, "Financial ecosystem; public and private banks, IFCI, SIDBI, RRBs, cooperative banks, NBFCs", 2.5),
    ("EBE-4",  "EBE",  4, 2, "Capital market basics, finance for SMEs and start-ups; PYQ + revision", 2.0),

    # EBE-5
    ("EBE-5",  "EBE",  5, 1, "Primary, secondary and tertiary sectors; agriculture and services scenario", 2.0),
    ("EBE-5",  "EBE",  5, 2, "Agricultural and industrial policies, balance of payments and trade, foreign investment; PYQ", 1.5),

    # EBE-6
    ("EBE-6",  "EBE",  6, 1, "Government initiatives for entrepreneurship, need, bottlenecks; PYQ + revision", 1.5),

    # EBE-7
    ("EBE-7",  "EBE",  7, 1, "Overview, features and factors of business environment", 2.0),
    ("EBE-7",  "EBE",  7, 2, "Economic, socio-cultural, political, legal and technological environment", 2.0),
    ("EBE-7",  "EBE",  7, 3, "Ease of Doing Business (World Bank, DPIIT); PYQ + revision", 1.5),

    # EBE-8
    ("EBE-8",  "EBE",  8, 1, "NITI Aayog, MCA, SEBI, RBI, IBBI, CCI, NCLT, NCLAT — roles and functions", 2.5),
    ("EBE-8",  "EBE",  8, 2, "PYQ + revision", 1.0),

    # EBE-9
    ("EBE-9",  "EBE",  9, 1, "WTO, ADB, OECD, World Bank (IFC, IDC), EBRD, OPEC; PYQ + revision", 2.0),

    # EBE-10
    ("EBE-10", "EBE", 10, 1, "Preservation of environment, sustainability, NGRBC; GoI and SEBI initiatives; international initiatives; PYQ", 1.5),

    # EBE-11
    ("EBE-11", "EBE", 11, 1, "AI evolution, types (narrow/general), business usage; PYQ + revision", 1.5),

    # EBE-12
    ("EBE-12", "EBE", 12, 1, "Good governance, CG evolution, management of a company, ancient scriptures", 2.0),
    ("EBE-12", "EBE", 12, 2, "Legal framework, mandatory reporting, CG report, ESG developments, case studies, ICSI Stewardship Principles", 2.5),
    ("EBE-12", "EBE", 12, 3, "PYQ + revision", 1.5),

    # BLM-1
    ("BLM-1",  "BLM",  1, 1, "Meaning, relevance, sources, terminology and maxims, citation; emerging legislations; PYQ", 2.0),

    # BLM-2
    ("BLM-2",  "BLM",  2, 1, "Basic concepts, types of companies (private, public, OPC, etc.)", 2.0),
    ("BLM-2",  "BLM",  2, 2, "Board, management, shareholders; PYQ + revision", 2.0),

    # BLM-3
    ("BLM-3",  "BLM",  3, 1, "Meaning, essentials of valid contract, offer, acceptance, consideration, capacity", 2.5),
    ("BLM-3",  "BLM",  3, 2, "Free consent, void/voidable contracts, performance, discharge, remedies", 2.0),
    ("BLM-3",  "BLM",  3, 3, "Indemnity, guarantee, bailment, pledge, agency; PYQ + revision", 2.5),

    # BLM-4
    ("BLM-4",  "BLM",  4, 1, "Partnership: nature (co-ownership, HUF), deed, rights & liabilities, implied authority, registration, dissolution", 2.0),
    ("BLM-4",  "BLM",  4, 2, "LLP Act: concept, formation, partnership vs LLP; PYQ + revision", 1.5),

    # BLM-5
    ("BLM-5",  "BLM",  5, 1, "Essentials; sale vs agreement to sell, bailment, hire-purchase; conditions and warranties", 2.0),
    ("BLM-5",  "BLM",  5, 2, "Title by non-owners, caveat emptor, performance, rights of unpaid seller; PYQ + revision", 1.5),

    # BLM-6
    ("BLM-6",  "BLM",  6, 1, "Definition, types, parties, material alteration, crossing, payment and collection, presumptions; PYQ + revision", 2.5),

    # BLM-7
    ("BLM-7",  "BLM",  7, 1, "Genesis of management (Vedic to industrial era), meaning, features, art/science/profession", 2.0),
    ("BLM-7",  "BLM",  7, 2, "Management styles; PYQ + revision", 1.5),

    # BLM-8
    ("BLM-8",  "BLM",  8, 1, "Planning, organising, staffing, directing, coordinating", 2.5),
    ("BLM-8",  "BLM",  8, 2, "Reporting and budgeting (POSDCORB); PYQ + revision", 2.0),

    # BLM-9
    ("BLM-9",  "BLM",  9, 1, "Fayol's 14 principles of management; Taylor's scientific management; PYQ + revision", 2.0),

    # BLM-10
    ("BLM-10", "BLM", 10, 1, "Significance of management theories for CS; small case studies; PYQ + revision", 1.5),
]

# ─── BUILD WORKBOOK ──────────────────────────────────────────────────────────

wb = Workbook()

# README
ws = wb.active; ws.title = "README"
lines = [
    "cseet_data.xlsx — CSEET (Restructured) Data File",
    "",
    "Sheets:",
    "  Subjects  — one row per paper-subject (code, name, paper label, font/fill hex)",
    "  Papers    — one row per paper (code, name, day, marks, duration, exam date)",
    "  Chapters  — one row per chapter (chapter key, subject key, ch no, ch name, marks, priority, part)",
    "  Units     — one row per unit/sub-topic (chapter key, subject key, ch no, unit no, desc, hours)",
    "",
    "Exam dates (February 2027):",
    "  Paper 1 BC  – 1 Feb 2027   Paper 2 FoA – 2 Feb 2027",
    "  Paper 3 EBE – 3 Feb 2027   Paper 4 BLM – 4 Feb 2027",
    "",
    "Source: ICSI Restructured CSEET Syllabus (Dec 2025), official Feb 2027 timetable.",
    "To update: edit this file and run python cseet_build.py",
]
for i, line in enumerate(lines, 1):
    ws.cell(row=i, column=1, value=line).font = Font(name="Arial", size=10)
ws.column_dimensions["A"].width = 80

# Papers
wp = wb.create_sheet("Papers")
hdr_row(wp, 1, ["Paper Code", "Paper Name", "Group", "Marks", "Duration", "Exam Date (YYYY-MM-DD)"])
for i, row in enumerate(PAPERS, 2):
    for c, v in enumerate(row, 1):
        cell(wp, i, c, v)
for col, w in zip("ABCDEF", [12, 55, 8, 8, 20, 22]):
    wp.column_dimensions[get_column_letter(col.encode()[0] - 64)].width = w

# Subjects
ws2 = wb.create_sheet("Subjects")
hdr_row(ws2, 1, ["Subject Key", "Subject Name", "Paper Label", "Hex Font Color", "Hex Fill Color"])
for i, row in enumerate(SUBJECTS, 2):
    for c, v in enumerate(row, 1):
        cell(ws2, i, c, v)
for col, w in zip("ABCDE", [12, 44, 24, 16, 16]):
    ws2.column_dimensions[get_column_letter(col.encode()[0] - 64)].width = w

# Chapters
wc = wb.create_sheet("Chapters")
hdr_row(wc, 1, ["Chapter Key", "Subject Key", "Chapter No", "Chapter Name", "Approx Marks", "Priority", "Part (for split papers)"])
for i, row in enumerate(CHAPTERS, 2):
    for c, v in enumerate(row, 1):
        cell(wc, i, c, v)
for col, w in zip("ABCDEFG", [12, 10, 10, 50, 14, 10, 20]):
    wc.column_dimensions[get_column_letter(col.encode()[0] - 64)].width = w

# Units
wu = wb.create_sheet("Units")
hdr_row(wu, 1, ["Chapter Key", "Subject Key", "Chapter No", "Unit No", "Unit Description", "Study Hours"])
for i, row in enumerate(UNITS, 2):
    for c, v in enumerate(row, 1):
        cell(wu, i, c, v)
for col, w in zip("ABCDEF", [12, 10, 10, 8, 80, 12]):
    wu.column_dimensions[get_column_letter(col.encode()[0] - 64)].width = w

os.makedirs(HERE, exist_ok=True)
wb.save(OUT)
print(f"Written: {OUT}")
print(f"  Subjects: {len(SUBJECTS)}")
print(f"  Papers:   {len(PAPERS)}")
print(f"  Chapters: {len(CHAPTERS)}")
print(f"  Units:    {len(UNITS)}")
