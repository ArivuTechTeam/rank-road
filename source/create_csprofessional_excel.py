"""
Creates cs_professional_data.xlsx — data for the CS Professional roadmap.

CS Professional (Syllabus 2022):
  Group 1: Papers 1–4 (P4 = Elective 1, open book)
  Group 2: Papers 5–7 (P7 = Elective 2, open book)

For the roadmap we build plans for each group and "both groups".
Elective papers are handled as generic "Elective 1" / "Elective 2" slots
(students choose one of the 6/5 options); the chapters we include are for
the most common elective choices.

Default elective assumption:
  Elective 1 → 4.1 CSR & Social Governance (most common for first-attempt students)
  Elective 2 → 7.2 GST & Corporate Tax Planning (highest demand / overlap with TLP)
"""
import os, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
OUT  = os.path.join(HERE, "cs_professional_data.xlsx")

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
    # Group 1
    ("ESG",   "ESG – Principles and Practice",          "Paper 1 – ESG",   "1F4E3D", "E2F0D9"),
    ("DPA",   "Drafting, Pleadings and Appearances",    "Paper 2 – DPA",   "1F3864", "DCE6F1"),
    ("CMADD", "Compliance Mgmt, Audit & Due Diligence", "Paper 3 – CMADD", "7F3F00", "FCE4D6"),
    ("EL1",   "Elective 1 (CSR & Social Governance)",  "Paper 4 – EL1",   "4E1F4E", "F0DCF0"),
    # Group 2
    ("SMCF",  "Strategic Management & Corporate Finance","Paper 5 – SMCF",  "0B5563", "D9F0F2"),
    ("CRVI",  "Corporate Restructuring, Val & Insolvency","Paper 6 – CRVI", "7F5500", "FFF0D9"),
    ("EL2",   "Elective 2 (GST & Corporate Tax Planning)","Paper 7 – EL2", "1A4E00", "E6F2DA"),
]

# June 2027 timetable — not officially announced; using pattern from past sessions
# (past: Professional runs same dates as Executive, days 1–7, with day 5 = 25 Dec skip)
# Pattern 2027: Professional June 2027 — TENTATIVE, based on past cycle
# Using placeholder dates; student should verify at icsi.edu
PAPERS = [
    ("ESG",   "Paper 1 – ESG – Principles and Practice",               "Group 1", 100, "3h + 15 min",      "2027-06-02"),
    ("DPA",   "Paper 2 – Drafting, Pleadings and Appearances",          "Group 1", 100, "3h + 15 min",      "2027-06-04"),
    ("CMADD", "Paper 3 – Compliance Mgmt, Audit & Due Diligence",       "Group 1", 100, "3h + 15 min",      "2027-06-07"),
    ("EL1",   "Paper 4 – Elective 1 (open book)",                       "Group 1", 100, "open book, 3h",    "2027-06-09"),
    ("SMCF",  "Paper 5 – Strategic Management & Corporate Finance",      "Group 2", 100, "3h + 15 min",      "2027-06-03"),
    ("CRVI",  "Paper 6 – Corporate Restructuring, Val & Insolvency",     "Group 2", 100, "3h + 15 min",      "2027-06-06"),
    ("EL2",   "Paper 7 – Elective 2 (open book)",                        "Group 2", 100, "open book, 3h",    "2027-06-08"),
]

# Chapters — one row per chapter (or grouped chapters)
# ESG Paper 1 (Part I 65 marks, Part II Risk 20, Part III Reporting 15)
CHAPTERS = [
    ("ESG-1",   "ESG",   1,  "Conceptual Framework of CG & Legislative Framework",    "10–14", "High",   "Part I"),
    ("ESG-2",   "ESG",   2,  "Board Effectiveness",                                   "8–12",  "High",   "Part I"),
    ("ESG-3",   "ESG",   3,  "Board Processes, Committees, Disclosures",              "10–14", "High",   "Part I"),
    ("ESG-4",   "ESG",   4,  "Data Governance, Stakeholders, Business Ethics",        "8–12",  "Medium", "Part I"),
    ("ESG-5",   "ESG",   5,  "Environment, CSR, Green Initiatives, Governance Influencers","8–12","Medium","Part I"),
    ("ESG-6",   "ESG",   6,  "Risk Management",                                       "15–20", "High",   "Part II"),
    ("ESG-7",   "ESG",   7,  "Sustainability Reporting",                              "12–15", "High",   "Part III"),

    # DPA Paper 2 (Part I 70, Part II 30)
    ("DPA-1",   "DPA",   1,  "Types of Documents, Principles of Drafting, Laws",      "12–16", "High",   "Part I"),
    ("DPA-2",   "DPA",   2,  "Agreements, Deeds, Documents; Commercial Contracts",    "14–18", "High",   "Part I"),
    ("DPA-3",   "DPA",   3,  "Documents under Companies Act; Opinion Writing",        "10–14", "High",   "Part I"),
    ("DPA-4",   "DPA",   4,  "Judicial Framework, Pleadings, Advocacy",               "10–14", "High",   "Part II"),
    ("DPA-5",   "DPA",   5,  "Applications: Companies Act, SEBI, Other Regulators",   "12–16", "High",   "Part II"),

    # CMADD Paper 3 (Part I 40, Part II 60)
    ("CMADD-1", "CMADD", 1,  "Compliance Framework, Documentation, Signing & Certification","10–14","High","Part I"),
    ("CMADD-2", "CMADD", 2,  "Legal Framework for CS; Ethics; Non-compliances",       "12–16", "High",   "Part I"),
    ("CMADD-3", "CMADD", 3,  "Concepts of Audits; Audit Engagement (CSAS-1 to 3)",   "14–18", "High",   "Part II"),
    ("CMADD-4", "CMADD", 4,  "Secretarial Audit (CSAS-4); Internal & Performance Audit","12–16","High",  "Part II"),
    ("CMADD-5", "CMADD", 5,  "Peer and Quality Review; Due Diligence",                "8–12",  "Medium", "Part II"),

    # EL1 — Elective 1: CSR & Social Governance (Part I 50, Part II 50)
    ("EL1-1",   "EL1",   1,  "CSR Policy, Projects, Impact Assessment, Audit",        "20–25", "High",   "Part I"),
    ("EL1-2",   "EL1",   2,  "CSR Guidelines (CPSEs, Insurers, Banks); CSR & SDGs",   "10–15", "Medium", "Part I"),
    ("EL1-3",   "EL1",   3,  "Social Governance Framework",                           "12–16", "High",   "Part II"),
    ("EL1-4",   "EL1",   4,  "Social Stock Exchange, Non-Corporate Entities",         "10–14", "Medium", "Part II"),
    ("EL1-5",   "EL1",   5,  "Societies, Trusts, Partnerships, Meetings; Reporting & Foreign Funding","8–12","Low","Part II"),

    # SMCF Paper 5 (Part I 40, Part II 60)
    ("SMCF-1",  "SMCF",  1,  "Strategic Management; Environment Analysis (Porter)",   "10–14", "High",   "Part I"),
    ("SMCF-2",  "SMCF",  2,  "Business Policy; Strategic Analysis (SWOT, BCG, Ansoff, GE)","10–14","High","Part I"),
    ("SMCF-3",  "SMCF",  3,  "Competitive Positioning; Multi-business Firm Cases",    "8–12",  "Medium", "Part I"),
    ("SMCF-4",  "SMCF",  4,  "Sources of Funding; Raising Equity (IPO, QIP, REIT, AIF, IFSC)","14–18","High","Part II"),
    ("SMCF-5",  "SMCF",  5,  "Raising Debt; Foreign Funding (ECB, ADR/GDR, FCCB)",   "12–16", "High",   "Part II"),
    ("SMCF-6",  "SMCF",  6,  "Intermediaries; Project Evaluation",                   "8–12",  "Medium", "Part II"),

    # CRVI Paper 6 (Part I 40, Part II 20, Part III 40)
    ("CRVI-1",  "CRVI",  1,  "Types of Restructuring; Acquisition; M&A Process & Documentation","10–14","High","Part I"),
    ("CRVI-2",  "CRVI",  2,  "Accounting (AS-14/Ind AS 103); Tax & Stamp Duty; Combinations","10–14","High","Part I"),
    ("CRVI-3",  "CRVI",  3,  "Regulatory Approvals; Fast Track & Cross Border Mergers","8–12",  "Medium", "Part I"),
    ("CRVI-4",  "CRVI",  4,  "Business Valuation Overview; Valuation for Restructuring","14–20","High",   "Part II"),
    ("CRVI-5",  "CRVI",  5,  "IBC: CIRP, Resolution Strategies, CoC, Resolution Plan","12–16", "High",   "Part III"),
    ("CRVI-6",  "CRVI",  6,  "PPIRP; Cross Border Insolvency; Liquidation; SARFAESI; Winding-up","10–14","Medium","Part III"),

    # EL2 — Elective 2: GST & Corporate Tax Planning (Part I 70, Part II 30)
    ("EL2-1",   "EL2",   1,  "GST Overview; Supply; Time, Value and Place of Supply", "12–16", "High",   "Part I"),
    ("EL2-2",   "EL2",   2,  "ITC; GST Procedures; Assessment and Appeals",           "14–18", "High",   "Part I"),
    ("EL2-3",   "EL2",   3,  "Search, Penalties; Compliance Rating",                  "10–14", "Medium", "Part I"),
    ("EL2-4",   "EL2",   4,  "Tax Planning: Nature, Location, Managerial Decisions",  "10–14", "High",   "Part II"),
    ("EL2-5",   "EL2",   5,  "Tax Planning: Business Restructuring",                  "10–14", "High",   "Part II"),
]

# Units
UNITS = [
    # ESG-1
    ("ESG-1",   "ESG",  1, 1, "CG evolution, codes (UK/OECD/G20), international frameworks; CG for listed, unlisted, PSUs, banks, insurers", 3.0),
    ("ESG-1",   "ESG",  1, 2, "Stewardship Code; ICSI Guiding Principles; PYQ + revision", 2.0),

    # ESG-2
    ("ESG-2",   "ESG",  2, 1, "Role clarity, board composition, duties, diversity, independence; Code of conduct, conflicts, RPTs", 2.5),
    ("ESG-2",   "ESG",  2, 2, "Board's role in insider trading; PYQ + revision", 1.5),

    # ESG-3
    ("ESG-3",   "ESG",  3, 1, "Board processes per Secretarial Standards; board committees; building better boards", 2.5),
    ("ESG-3",   "ESG",  3, 2, "Governance in professionally managed vs promoter-driven companies; website disclosures; PYQ", 2.5),
    ("ESG-3",   "ESG",  3, 3, "Board training, evaluation, succession planning; PYQ + revision", 2.0),

    # ESG-4
    ("ESG-4",   "ESG",  4, 1, "Data governance framework, vigil mechanism, stakeholder rights", 2.0),
    ("ESG-4",   "ESG",  4, 2, "Human rights, POSH, gender parity, anti-bribery; business ethics; PYQ", 2.0),

    # ESG-5
    ("ESG-5",   "ESG",  5, 1, "Energy, SDG mapping, emissions, water and waste; green initiatives", 2.0),
    ("ESG-5",   "ESG",  5, 2, "Proxy advisers, institutional investors, role of CS in ESG; PYQ + revision", 2.0),

    # ESG-6
    ("ESG-6",   "ESG",  6, 1, "Risk identification, assessment and mitigation; Risk Management Committee", 2.0),
    ("ESG-6",   "ESG",  6, 2, "Internal control, climate risk, fraud risk, reputation risk, BCP", 2.0),
    ("ESG-6",   "ESG",  6, 3, "Crisis and disaster management, cyber risk, role of CS; PYQ + revision", 2.0),

    # ESG-7
    ("ESG-7",   "ESG",  7, 1, "Sustainability audit, ESG rating, Integrated Reporting, GRI, BRSR; PYQ + revision", 3.0),

    # DPA-1
    ("DPA-1",   "DPA",  1, 1, "Deeds, agreements, notices, bonds; components and language of drafting", 2.5),
    ("DPA-1",   "DPA",  1, 2, "Laws relating to drafting: stamping, specific relief, sale, mortgage, lease, gift, registration, POA", 2.5),
    ("DPA-1",   "DPA",  1, 3, "PYQ + practice drafting", 2.0),

    # DPA-2
    ("DPA-2",   "DPA",  2, 1, "Agreements and deeds: POA, lease, mortgage, sale deed, NI Act s.138 notices", 2.5),
    ("DPA-2",   "DPA",  2, 2, "Commercial contracts: JV, franchise, NDA, e-contracts, SPA, SHA; debenture trust deed; resolutions", 2.5),
    ("DPA-2",   "DPA",  2, 3, "PYQ + practice drafting", 2.0),

    # DPA-3
    ("DPA-3",   "DPA",  3, 1, "Documents under Companies Act; opinion writing: facts, law, research, form", 2.5),
    ("DPA-3",   "DPA",  3, 2, "Commercial contract management: negotiation, tracking, renewal, breach; PYQ", 2.0),

    # DPA-4
    ("DPA-4",   "DPA",  4, 1, "Courts and tribunals, judicial framework; plaint, written statement, writs, SLP, affidavits", 2.5),
    ("DPA-4",   "DPA",  4, 2, "Legal notices, court craft and etiquette; PYQ + revision", 2.0),

    # DPA-5
    ("DPA-5",   "DPA",  5, 1, "Applications under Companies Act: NCLT/NCLAT, oppression and mismanagement, class action, compounding", 3.0),
    ("DPA-5",   "DPA",  5, 2, "SEBI adjudication and SAT; other regulators (CCI, RBI, ED, RERA, IPR); PYQ + revision", 2.5),

    # CMADD-1
    ("CMADD-1", "CMADD", 1, 1, "Compliance framework, applicable laws, risk assessment, compliance tools, records management", 2.5),
    ("CMADD-1", "CMADD", 1, 2, "PCS certifications, annual return preparation; PYQ + revision", 2.0),

    # CMADD-2
    ("CMADD-2", "CMADD", 2, 1, "CS Act 1980; disciplinary mechanism; ICSI Code of Conduct", 2.5),
    ("CMADD-2", "CMADD", 2, 2, "Prosecution, compounding, non-compliances and adjudication; PYQ + revision", 2.0),

    # CMADD-3
    ("CMADD-3", "CMADD", 3, 1, "Concepts of secretarial, CG, CSR, cyber, forensic and social audits", 2.5),
    ("CMADD-3", "CMADD", 3, 2, "Audit engagement (CSAS-1), audit principles, process (CSAS-2), forming an opinion (CSAS-3)", 3.0),
    ("CMADD-3", "CMADD", 3, 3, "Sampling, evidence, report drafting; PYQ + revision", 2.0),

    # CMADD-4
    ("CMADD-4", "CMADD", 4, 1, "Secretarial Audit (CSAS-4): scope, fraud reporting, MR-3 format", 2.5),
    ("CMADD-4", "CMADD", 4, 2, "Internal & performance audit; peer and quality review (Quality Review Board); PYQ + revision", 2.5),

    # CMADD-5
    ("CMADD-5", "CMADD", 5, 1, "Legal, financial and bank due diligence; PYQ + revision", 2.5),

    # EL1 (open book — focus on application and case-based answers)
    ("EL1-1",   "EL1",  1, 1, "CSR policy, committee, activities and eligible activities; CSR expenditure and ongoing projects", 2.5),
    ("EL1-1",   "EL1",  1, 2, "Impact assessment, CSR audit; companies covered; PYQ + case-based practice", 2.5),
    ("EL1-2",   "EL1",  2, 1, "CSR guidelines for CPSEs, insurers and banks; CSR & SDG mapping; Impact of CSR; PYQ", 2.5),
    ("EL1-3",   "EL1",  3, 1, "Social governance framework, good governance for NGOs and trusts; PYQ + case studies", 2.5),
    ("EL1-4",   "EL1",  4, 1, "Social Stock Exchange: concept, eligibility, disclosure requirements; non-corporate entities overview; PYQ", 2.5),
    ("EL1-5",   "EL1",  5, 1, "Societies, trusts, partnerships — registration, management, meetings; reporting and foreign funding; PYQ", 2.0),

    # SMCF-1
    ("SMCF-1",  "SMCF", 1, 1, "Strategic management overview; Porter's Five Forces, value chain, diamond model", 2.5),
    ("SMCF-1",  "SMCF", 1, 2, "Environmental analysis, industry lifecycle; PYQ + revision", 2.0),

    # SMCF-2
    ("SMCF-2",  "SMCF", 2, 1, "Business policy, vision/mission; SWOT, TOWS matrix; BCG, GE, Ansoff growth strategies", 3.0),
    ("SMCF-2",  "SMCF", 2, 2, "PYQ + strategic analysis case studies", 2.0),

    # SMCF-3
    ("SMCF-3",  "SMCF", 3, 1, "Competitive positioning strategies; multi-business firm cases and strategic controls; PYQ + revision", 2.5),

    # SMCF-4
    ("SMCF-4",  "SMCF", 4, 1, "Sources of long-term funding, cost and risk; raising equity — IPO, FPO, QIP, rights, bonus", 2.5),
    ("SMCF-4",  "SMCF", 4, 2, "REIT, InvIT, AIFs, IFSC listing; regulatory framework for each; PYQ + revision", 2.5),

    # SMCF-5
    ("SMCF-5",  "SMCF", 5, 1, "Raising debt: NCDs, perpetual bonds, CPs, CDs; foreign funding institutions", 2.5),
    ("SMCF-5",  "SMCF", 5, 2, "ECB framework, ADR/GDR, FCCB; PYQ + revision", 2.0),

    # SMCF-6
    ("SMCF-6",  "SMCF", 6, 1, "Intermediaries in capital raising; project evaluation (NPV, IRR, payback, EVA); PYQ + revision", 2.5),

    # CRVI-1
    ("CRVI-1",  "CRVI", 1, 1, "Types of restructuring (merger, demerger, acquisition, reverse merger); acquisition strategy", 2.0),
    ("CRVI-1",  "CRVI", 1, 2, "M&A process and documentation: MOU, LOI, SPA, SHA; valuation and due diligence overview; PYQ", 2.5),

    # CRVI-2
    ("CRVI-2",  "CRVI", 2, 1, "Accounting for amalgamation (AS-14) and business combination (Ind AS 103); pooling vs acquisition method", 2.5),
    ("CRVI-2",  "CRVI", 2, 2, "Tax implications, stamp duty; CCI combinations (thresholds, exemptions); PYQ + revision", 2.5),

    # CRVI-3
    ("CRVI-3",  "CRVI", 3, 1, "Regulatory approvals (SEBI, RBI, NCLT, CCI); fast-track mergers (Section 233); cross-border mergers; PYQ", 2.5),

    # CRVI-4
    ("CRVI-4",  "CRVI", 4, 1, "Overview of business valuation: purpose, standards, approaches (income, market, asset)", 2.5),
    ("CRVI-4",  "CRVI", 4, 2, "Valuation for restructuring: share exchange ratio, valuation report; PYQ + practice numericals", 3.0),

    # CRVI-5
    ("CRVI-5",  "CRVI", 5, 1, "IBC: CIRP initiation (financial and operational creditors, corporate debtor)", 2.5),
    ("CRVI-5",  "CRVI", 5, 2, "IP/IRP/RP roles; Committee of Creditors; Resolution Plan; timelines; PYQ + revision", 2.5),

    # CRVI-6
    ("CRVI-6",  "CRVI", 6, 1, "PPIRP; cross-border insolvency (Model Law, UNCITRAL); voluntary liquidation; SARFAESI", 2.0),
    ("CRVI-6",  "CRVI", 6, 2, "Winding-up by Tribunal; strike-off and restoration; PYQ + revision", 2.0),

    # EL2 (open book — GST & Corporate Tax Planning)
    ("EL2-1",   "EL2",  1, 1, "GST constitutional framework, levy, CGST/IGST/SGST; taxable supply, exemptions, composition, reverse charge", 2.5),
    ("EL2-1",   "EL2",  1, 2, "Time, value and place of supply; PYQ + practice problems", 2.0),
    ("EL2-2",   "EL2",  2, 1, "ITC conditions, ISD, order of utilisation; registration, invoices, e-way bill, returns, refund, QRMP", 3.0),
    ("EL2-2",   "EL2",  2, 2, "Assessment, search and penalties; PYQ + practice problems", 2.0),
    ("EL2-3",   "EL2",  3, 1, "Compliance rating and GST practitioners; PYQ + revision drill", 2.0),
    ("EL2-4",   "EL2",  4, 1, "Tax planning concepts: nature, timing and character of transactions; location of business decisions", 2.5),
    ("EL2-4",   "EL2",  4, 2, "Managerial decisions with tax implications (leasing vs buying, make vs buy, dividend policy); PYQ", 2.0),
    ("EL2-5",   "EL2",  5, 1, "Tax planning in business restructuring: mergers, demergers, slump sale; stamp duty; PYQ + case studies", 2.5),
]

# ─── BUILD WORKBOOK ──────────────────────────────────────────────────────────

wb = Workbook()

ws = wb.active; ws.title = "README"
lines = [
    "cs_professional_data.xlsx — CS Professional (Syllabus 2022) Data File",
    "",
    "Sheets: Subjects | Papers | Chapters | Units",
    "",
    "Exam dates (June 2027 — TENTATIVE, NOT officially announced; verify at icsi.edu):",
    "  P1 ESG 2 Jun  P2 DPA 4 Jun  P3 CMADD 7 Jun  P4 EL1 9 Jun",
    "  P5 SMCF 3 Jun  P6 CRVI 6 Jun  P7 EL2 8 Jun",
    "",
    "Elective defaults: Elective 1 = CSR & Social Governance (4.1); Elective 2 = GST & Corporate Tax Planning (7.2)",
    "To change electives: replace EL1 and EL2 chapters/units in this file and re-run python cspro_build.py",
    "",
    "Source: ICSI Syllabus 2022 (May 2025 reprint), Dec 2026 exam timetable pattern.",
    "To update: edit this file and run python cspro_build.py",
]
for i, line in enumerate(lines, 1):
    ws.cell(row=i, column=1, value=line).font = Font(name="Arial", size=10)
ws.column_dimensions["A"].width = 80

wp = wb.create_sheet("Papers")
hdr_row(wp, 1, ["Paper Code", "Paper Name", "Group", "Marks", "Duration", "Exam Date (YYYY-MM-DD)"])
for i, row in enumerate(PAPERS, 2):
    for c, v in enumerate(row, 1):
        cell(wp, i, c, v)
for col, w in zip("ABCDEF", [12, 65, 10, 8, 20, 22]):
    wp.column_dimensions[get_column_letter(col.encode()[0] - 64)].width = w

ws2 = wb.create_sheet("Subjects")
hdr_row(ws2, 1, ["Subject Key", "Subject Name", "Paper Label", "Hex Font Color", "Hex Fill Color"])
for i, row in enumerate(SUBJECTS, 2):
    for c, v in enumerate(row, 1):
        cell(ws2, i, c, v)
for col, w in zip("ABCDE", [12, 50, 28, 16, 16]):
    ws2.column_dimensions[get_column_letter(col.encode()[0] - 64)].width = w

wc = wb.create_sheet("Chapters")
hdr_row(wc, 1, ["Chapter Key", "Subject Key", "Chapter No", "Chapter Name", "Approx Marks", "Priority", "Part (for split papers)"])
for i, row in enumerate(CHAPTERS, 2):
    for c, v in enumerate(row, 1):
        cell(wc, i, c, v)
for col, w in zip("ABCDEFG", [12, 10, 10, 60, 14, 10, 20]):
    wc.column_dimensions[get_column_letter(col.encode()[0] - 64)].width = w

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
