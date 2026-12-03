import datetime as dt
D = dt.date

# CS Executive – 7 papers, 2 groups
# Group 1: Papers 1–4  |  Group 2: Papers 5–7
# Each paper 100 marks, 3 h + 15 min reading time

SUBJECTS = {
    "JIGL":  ("Jurisprudence, Interpretation & General Laws",   "Paper 1 – JIGL",        "1F4E3D", "E2F0D9"),
    "CLP":   ("Company Law & Practice",                         "Paper 2 – CLP",          "7F3F00", "FCE4D6"),
    "SBILL": ("Setting Up of Business, Industrial & Labour Laws","Paper 3 – SBILL",        "0B5563", "D9F0F2"),
    "CAFM":  ("Corporate Accounting & Financial Management",    "Paper 4 – CAFM",         "5B2C6F", "E4DFEC"),
    "CMSL":  ("Capital Market & Securities Laws",               "Paper 5 – CMSL",         "7A5A00", "FFF2CC"),
    "ECIPL": ("Economic, Commercial & IP Laws",                 "Paper 6 – ECIPL",        "2B2F7A", "E1E3F7"),
    "TLP":   ("Tax Laws & Practice",                            "Paper 7 – TLP",          "8A2452", "F7DDE8"),
}

# paper code -> (label, subjects, exam date)
# TODO: update exam dates once ICSI announces the schedule
PAPERS = {
    "JIGL":  ("Paper 1 – Jurisprudence, Interpretation & General Laws", ["JIGL"],         D(2027, 6, 2)),
    "CLP":   ("Paper 2 – Company Law & Practice",                        ["CLP"],          D(2027, 6, 4)),
    "SBILL": ("Paper 3 – Setting Up of Business, Industrial & Labour Laws", ["SBILL"],     D(2027, 6, 6)),
    "CAFM":  ("Paper 4 – Corporate Accounting & Financial Management",   ["CAFM"],         D(2027, 6, 8)),
    "CMSL":  ("Paper 5 – Capital Market & Securities Laws",              ["CMSL"],         D(2027, 6, 10)),
    "ECIPL": ("Paper 6 – Economic, Commercial & IP Laws",                ["ECIPL"],        D(2027, 6, 12)),
    "TLP":   ("Paper 7 – Tax Laws & Practice",                           ["TLP"],          D(2027, 6, 14)),
}

PAPER_TIME = "3 h + 15 min reading time, 100 marks"

P = "PYQ + RTP/MTP practice"

CH = {
# ─────────────────────────────────────────────────────────────────────────────
# PAPER 1 – JIGL (100 marks, 14 active chapters after Dec 2025 revisions)
# ─────────────────────────────────────────────────────────────────────────────
"JIGL": [
 (1,  "Sources of Law",                         [("Meaning, significance, jurisprudence & legal theory, schools, sources", 3), (P, 1)]),
 (2,  "Constitution of India",                  [("Framework, fundamental rights, DPSP, duties, legislative powers, judicial & executive framework, writ jurisdiction & types", 4), (P, 1.5)]),
 (3,  "Interpretation of Statutes",             [("Rules – literal, golden, mischief, harmonious; aids; Latin maxims; General Clauses Act 1897; reading Companies Act", 5), (P, 2)]),
 (4,  "Administrative Laws",                    [("Delegated legislation, natural justice, judicial review, tribunals", 3), (P, 1)]),
 (5,  "Law of Torts",                           [("Negligence, nuisance, defamation, vicarious liability, remedies", 3), (P, 1)]),
 (6,  "Civil Procedure Code",                   [("Jurisdiction, suits, decrees, interim orders, execution, appeals", 3), (P, 1)]),
 (7,  "Criminal Procedure & IPC",               [("FIR, arrest, bail, trial types, cognisable/non-cognisable offences, IPC key provisions", 4), (P, 1.5)]),
 (8,  "Indian Evidence Act",                    [("Facts, relevancy, admissibility, burden of proof, witnesses, documentary evidence", 3.5), (P, 1)]),
 (9,  "Limitation Act",                         [("Limitation periods, computation, acknowledgement, exclusions", 2.5), (P, 0.5)]),
 (10, "Arbitration, Mediation & Conciliation",  [("Arbitration agreement, award, enforcement; conciliation; Mediation Act 2023", 4), (P, 1.5)]),
 (11, "Right to Information Act",               [("Public authorities, information, exemptions, appeal, PIO duties", 2.5), (P, 0.5)]),
 (12, "Information Technology Act",             [("Digital signatures, e-contracts, cyber offences, intermediary liability, PDPB overview", 3), (P, 1)]),
 (13, "Contract Law",                           [("Contract essentials, void/voidable, offer & acceptance, consideration, performance, breach & remedies, agency, indemnity, guarantee, bailment", 4.5), (P, 1.5)]),
 (14, "Negotiable Instruments Act",             [("Cheques, bills, notes, holder in due course, dishonour, notice, liability", 3), (P, 1)]),
],
# ─────────────────────────────────────────────────────────────────────────────
# PAPER 2 – CLP (100 marks: Part I 60 + Part II 40)
# ─────────────────────────────────────────────────────────────────────────────
"CLP": [
 # Part I – 60 marks
 (1,  "Introduction to Company Law",            [("Historical background, features, types of companies, lifting corporate veil", 3), (P, 1)]),
 (2,  "Legal Status & Types of Companies",      [("OPC, small company, holding/subsidiary/associate, government company, foreign company", 3), (P, 1)]),
 (3,  "MOA and AOA",                            [("Form, contents, alteration, doctrine of ultra vires, indoor management", 2.5), (P, 1)]),
 (4,  "Shares & Share Capital",                 [("Kinds, issue, allotment, calls, forfeiture, sweat equity, ESOP, rights & bonus issue, buy-back, reduction of capital", 5), (P, 2)]),
 (5,  "Members & Shareholders",                 [("Membership, register, beneficial ownership, share transfer & transmission", 3), (P, 1)]),
 (6,  "Debt Instruments",                       [("Debentures, debenture trustees, DRR, bonds", 2.5), (P, 1)]),
 (7,  "Charges",                                [("Creation, registration, modification & satisfaction of charges, ROC filing", 2.5), (P, 1)]),
 (8,  "Distribution of Profits",                [("Dividend – sources, interim dividend, unpaid dividend, IEPF", 3), (P, 1)]),
 (9,  "Accounts & Auditors",                    [("Books of account, financial statements, board's report, audit appointment, rotation, removal, duties, CARO", 3.5), (P, 1.5)]),
 (10, "Compromise, Arrangement & Amalgamation", [("Sec 230–232 scheme, NCLT approval, merger/demerger, cross-border", 2.5), (P, 1)]),
 (11, "Dormant Company",                        [("Status, conditions, filing requirements", 1.5), (P, 0.5)]),
 # Part II – 40 marks
 (12, "General Meetings",                       [("AGM/EGM, notice, quorum, proxies, voting, postal ballot, resolutions, minutes, NCLT power", 4.5), (P, 2)]),
 (13, "Directors",                              [("Types, appointment, qualification, disqualification, vacation, removal, DIN, duties, liabilities", 3.5), (P, 1.5)]),
 (14, "Board Composition & Powers",             [("Independent directors, women directors, board committees, board powers, related-party transactions", 3), (P, 1)]),
 (15, "Board & Committee Meetings",             [("Notice, quorum, agenda, minutes, circular resolutions, committee structure", 3), (P, 1)]),
 (16, "Annual Report",                          [("Contents, board's report, MR-3, secretarial audit, integrated reporting", 2.5), (P, 1)]),
 (17, "KMP & Remuneration",                     [("KMP definitions, appointment, remuneration limits, managerial remuneration", 2.5), (P, 1)]),
],
# ─────────────────────────────────────────────────────────────────────────────
# PAPER 3 – SBILL (100 marks: Part I 60 + Part II 40)
# ─────────────────────────────────────────────────────────────────────────────
"SBILL": [
 # Part I – 60 marks
 (1,  "Selection of Business Organization",     [("Factors, sole proprietorship, partnership, company, LLP comparison", 1.5), (P, 0.5)]),
 (2,  "Corporate Entities – Companies",         [("Incorporation process, SPICe+, post-incorporation steps", 2), (P, 1)]),
 (3,  "Limited Liability Partnership",          [("LLP Act 2008 – incorporation, partners, designated partners, agreement, winding up, conversion", 3.5), (P, 1)]),
 (4,  "Startups",                               [("DPIIT recognition, tax benefits, Startup India, funding, compliance relaxations", 3), (P, 1)]),
 (5,  "MSMEs",                                  [("MSMED Act 2006, classification, Udyam registration, benefits, delayed payment remedies", 3), (P, 1)]),
 (6,  "Conversion of Entities",                 [("Partnership to LLP/company, LLP to company, OPC to private/public", 2.5), (P, 1)]),
 (7,  "Non-Corporate Entities",                 [("Partnership Act, Hindu undivided family, co-operative societies, trusts, societies", 3.5), (P, 1)]),
 (8,  "Financial Services Organizations",       [("Banks, NBFCs, insurance companies, mutual funds, stock exchanges – regulatory framework", 3.5), (P, 1.5)]),
 (9,  "Business Collaborations & Foreign Business", [("Joint ventures, collaborations, branch/liaison/WOS of foreign company, ODI basics", 2.5), (P, 1)]),
 (10, "Industry-specific Laws & Registrations", [("FSSAI, BIS, POLLUTION, SHOPS, ESI, PF, GST, import-export code, licensing", 4), (P, 1.5)]),
 # Part II – 40 marks
 (11, "Constitution & Labour Laws",             [("Constitutional provisions – Article 23, 24, 43, 43A; directive principles relevant to labour", 2.5), (P, 0.5)]),
 (12, "Evolution of Labour Legislation & Codes",[("Four labour codes – overview, applicability, key definitions", 3), (P, 1)]),
 (13, "Welfare & Working Conditions",           [("Occupational Safety, Health & Working Conditions Code 2020 – key provisions", 2.5), (P, 1)]),
 (14, "Industrial Relations",                   [("Industrial Relations Code 2020 – trade unions, strikes, lockouts, lay-off, retrenchment", 2.5), (P, 1)]),
 (15, "Wages",                                  [("Code on Wages 2019 – minimum wages, payment of wages, equal remuneration", 2.5), (P, 1)]),
 (16, "Social Security",                        [("Code on Social Security 2020 – PF, ESI, gratuity, maternity benefit, ESIC", 3), (P, 1)]),
 (17, "POSH Act, 2013",                         [("Definitions, ICC/LCC, complaint procedure, inquiry, penalties", 2), (P, 0.5)]),
],
# ─────────────────────────────────────────────────────────────────────────────
# PAPER 4 – CAFM (100 marks: Part I 60 + Part II 40)
# ─────────────────────────────────────────────────────────────────────────────
"CAFM": [
 # Part I – 60 marks (Accounting)
 (1,  "Introduction to Accounting",             [("Accounting concepts, standards overview, accounting equation, journal, ledger, trial balance", 3.5), (P, 1)]),
 (2,  "Corporate Accounting",                   [("Final accounts of companies, depreciation, provisions, reserves", 3.5), (P, 1.5)]),
 (3,  "Accounting Standards",                   [("Key AS – AS 1, 2, 10, 15, 22, 26 (selected provisions applicable at this level)", 3), (P, 1)]),
 (4,  "Share Capital Accounting",               [("Issue at par/premium/discount, calls in arrears, forfeiture, reissue, buy-back entries", 4.5), (P, 2)]),
 (5,  "Debentures & Related Aspects",           [("Issue, redemption methods, sinking fund, converted debentures, entries", 3.5), (P, 1.5)]),
 (6,  "Consolidation",                          [("Concept of CFS, minority interest, cost of control, simple consolidation problem", 3), (P, 1)]),
 (7,  "Financial Statement Analysis",           [("Ratio analysis, comparative FS, common-size, trend analysis", 3), (P, 1)]),
 (8,  "Cash Flows & Forecasting",               [("Cash flow statement (indirect method), projected FS", 2.5), (P, 1)]),
 # Part II – 40 marks (Financial Management)
 (9,  "Introduction to FM & Time Value",        [("Finance functions, role of CFO, time value – PV, FV, annuity, perpetuity", 2.5), (P, 0.5)]),
 (10, "Capital Budgeting",                      [("Payback, ARR, NPV, IRR, PI, risk in capital budgeting", 4), (P, 1.5)]),
 (11, "Cost of Capital & Capital Structure",    [("Kd, Ke, WACC, capital structure theories, EBIT-EPS analysis", 3.5), (P, 1.5)]),
 (12, "Dividend Decisions",                     [("Dividend models – Walter, Gordon, MM, relevance vs irrelevance", 2), (P, 0.5)]),
 (13, "Working Capital Management",             [("Working capital estimation, inventory, receivables, cash management, payables", 3.5), (P, 1.5)]),
 (14, "Security Analysis & Valuation",          [("Fundamental vs technical analysis, bond valuation, equity valuation, CAPM basics", 3), (P, 1)]),
],
# ─────────────────────────────────────────────────────────────────────────────
# PAPER 5 – CMSL (100 marks: Part I 40 + Part II 60)
# ─────────────────────────────────────────────────────────────────────────────
"CMSL": [
 # Part I – 40 marks
 (1,  "Basics of Capital Market & Secondary Market", [("Primary vs secondary market, stock exchanges, trading mechanism, indices, clearing & settlement", 4), (P, 1.5)]),
 (2,  "SCRA 1956 & SEBI Act 1992",             [("SCRA provisions, SEBI constitution, powers, functions, enforcement, penalties", 4), (P, 1.5)]),
 (3,  "Depositories & Market Intermediaries",   [("Depositories Act 1996, DPs, NSDL/CDSL, brokers, sub-brokers, registrars", 2.5), (P, 1)]),
 (4,  "IFSCA & IFSCs",                         [("GIFT City IFSC, IFSCA Act, regulatory framework, special regime", 2.5), (P, 0.5)]),
 # Part II – 60 marks
 (5,  "Issue of Securities",                    [("SEBI ICDR Regulations – IPO, FPO, rights issue, preferential allotment, QIP, NCS", 5), (P, 2)]),
 (6,  "Listing Obligations & Disclosure (LODR)",[("SEBI LODR – continuous disclosure, board committees, related-party transactions, corporate governance", 4.5), (P, 1.5)]),
 (7,  "Takeovers, Insider Trading & PFUTP",     [("SEBI Takeover Code – open offer, exemptions; Insider Trading – UPSI, trading plans; PFUTP – manipulation, front-running", 5), (P, 2)]),
 (8,  "Delisting, Buy-back, Mutual Funds & CIS",[("Delisting regulations, buy-back via open market/tender, MF structure, AIF, CIS", 3), (P, 1)]),
],
# ─────────────────────────────────────────────────────────────────────────────
# PAPER 6 – ECIPL (100 marks: Part I 60 + Part II 40)
# ─────────────────────────────────────────────────────────────────────────────
"ECIPL": [
 # Part I – 60 marks
 (1,  "FEMA, FDI & ODI",                        [("FEMA – residential status, current & capital account, compounding; FDI – sectoral caps, routes, approval; ODI framework", 4.5), (P, 1.5)]),
 (2,  "Foreign Trade Policy & SEZ",             [("FTP 2023 – export promotion schemes, MEIS/SEIS successors, SEZ Act 2005, FTWZ, FCRA", 4), (P, 1.5)]),
 (3,  "PMLA 2002",                              [("Scheduled offences, attachment, adjudication, obligations of reporting entities, KYC", 3), (P, 1)]),
 (4,  "Competition Law",                        [("Competition Act 2002 – anti-competitive agreements, abuse of dominance, CCI, combinations, penalties", 3.5), (P, 1)]),
 (5,  "Consumer Protection",                    [("Consumer Protection Act 2019 – consumer definition, complaint, councils, e-commerce rules", 2.5), (P, 1)]),
 (6,  "Legal Metrology & RERA",                 [("Legal Metrology Act 2009 – weights & measures; RERA – promoter duties, registration, offences", 2.5), (P, 1)]),
 # Part II – 40 marks
 (7,  "Intellectual Property Laws",             [("Patents Act – patentability, application, rights, infringement; Trade Marks Act – registration, well-known marks, passing off; Copyright Act – works, authorship, infringement; Geographical Indications; Industrial Designs", 5), (P, 2)]),
],
# ─────────────────────────────────────────────────────────────────────────────
# PAPER 7 – TLP (100 marks: Part I Direct Tax 60 + Part II Indirect Tax 40)
# ─────────────────────────────────────────────────────────────────────────────
"TLP": [
 # Part I – Direct Tax 60 marks
 (1,  "Direct Tax Overview & Basic Concepts",   [("Income tax framework, previous year/assessment year, residential status, scope of income", 2.5), (P, 1)]),
 (2,  "Exempt Incomes",                         [("Section 10 exemptions – agricultural income, HUF, gratuity, PPF, LTA, HRA computation", 2.5), (P, 1)]),
 (3,  "Salary Income",                          [("Allowances, perquisites, standard deduction, retirement benefits, computation", 3.5), (P, 1.5)]),
 (4,  "Income from House Property",             [("Self-occupied vs let-out, annual value, deductions, unrealised rent, arrears", 2.5), (P, 1)]),
 (5,  "Profits & Gains of Business or Profession",  [("Admissible & inadmissible deductions, depreciation, specific business income provisions", 4), (P, 1.5)]),
 (6,  "Capital Gains",                          [("STCG, LTCG, computation, indexation, exemptions – 54, 54B, 54EC, 54F", 3.5), (P, 1.5)]),
 (7,  "Income from Other Sources",              [("Dividends, interest, lottery, family pension, residuary head", 2), (P, 0.5)]),
 (8,  "Clubbing, Set-off & Deductions",         [("Clubbing provisions, inter-source/inter-head set-off, carry forward; Chapter VI-A deductions – 80C, 80D, 80G, 80TTA", 3), (P, 1)]),
 (9,  "Computation for Various Entities",       [("Individual, HUF, firm, company – computation of total income & tax; 115BAC comparison, MAT basics", 4), (P, 1.5)]),
 (10, "Procedural Compliance",                  [("TDS key sections, advance tax, return filing, due dates, belated/revised/updated return, fees 234F", 3), (P, 1)]),
 # Part II – Indirect Tax 40 marks
 (11, "GST – Basics & Levy",                    [("Constitutional background, GST framework, supply, charge, RCM, composition, exemptions", 3.5), (P, 1)]),
 (12, "GST – Time, Value, Place, ITC & Procedures", [("Time of supply, value of supply, place of supply, ITC eligibility & blocked credits, registration, returns, e-way bill", 4), (P, 1.5)]),
 (13, "Customs",                                [("Customs Act – basic concepts, valuation, import-export procedures, baggage, warehousing, duty drawback", 3.5), (P, 1)]),
],
}

# (approx marks, priority)
# Marks ranges estimated from ICSI past papers and weightage guidelines
IMP = {
 "JIGL": {
    1: ("3–5","Low"),    2: ("5–8","Medium"),  3: ("8–12","High"),  4: ("4–6","Medium"),
    5: ("3–5","Low"),    6: ("4–6","Medium"),   7: ("5–8","Medium"), 8: ("4–6","Medium"),
    9: ("3–5","Low"),    10:("6–8","High"),     11:("3–5","Low"),    12:("4–6","Medium"),
    13:("8–12","High"),  14:("5–8","Medium"),
 },
 "CLP": {
    1: ("3–5","Low"),    2: ("3–5","Low"),      3: ("4–6","Medium"), 4: ("10–14","High"),
    5: ("4–6","Medium"), 6: ("4–6","Medium"),   7: ("3–5","Medium"), 8: ("4–6","Medium"),
    9: ("6–8","High"),   10:("4–6","Medium"),   11:("2–3","Low"),
    12:("8–12","High"),  13:("6–8","High"),     14:("5–8","Medium"), 15:("5–8","Medium"),
    16:("4–6","Medium"), 17:("4–6","Medium"),
 },
 "SBILL": {
    1: ("2–3","Low"),    2: ("3–5","Low"),      3: ("5–8","High"),   4: ("4–6","Medium"),
    5: ("4–6","Medium"), 6: ("3–5","Low"),      7: ("4–6","Medium"), 8: ("5–8","Medium"),
    9: ("3–5","Low"),    10:("6–8","High"),
    11:("2–3","Low"),    12:("5–8","High"),     13:("4–6","Medium"), 14:("5–8","Medium"),
    15:("4–6","Medium"), 16:("5–8","High"),     17:("3–5","Low"),
 },
 "CAFM": {
    1: ("3–5","Low"),    2: ("6–8","Medium"),   3: ("4–6","Medium"), 4: ("8–12","High"),
    5: ("6–8","High"),   6: ("4–6","Medium"),   7: ("5–8","Medium"), 8: ("4–6","Medium"),
    9: ("3–5","Low"),    10:("6–8","High"),     11:("6–8","High"),   12:("3–5","Medium"),
    13:("6–8","High"),   14:("4–6","Medium"),
 },
 "CMSL": {
    1: ("6–8","High"),   2: ("6–8","High"),     3: ("4–6","Medium"), 4: ("3–5","Low"),
    5: ("10–14","High"), 6: ("8–10","High"),    7: ("10–14","High"), 8: ("5–8","Medium"),
 },
 "ECIPL": {
    1: ("10–14","High"), 2: ("8–10","High"),    3: ("6–8","Medium"), 4: ("6–8","High"),
    5: ("4–6","Medium"), 6: ("3–5","Medium"),   7: ("12–16","High"),
 },
 "TLP": {
    1: ("2–4","Low"),    2: ("3–5","Medium"),   3: ("6–8","High"),   4: ("4–6","Medium"),
    5: ("6–8","High"),   6: ("6–8","High"),     7: ("3–5","Low"),    8: ("5–8","Medium"),
    9: ("6–8","High"),   10:("4–6","Medium"),
    11:("6–8","High"),   12:("8–10","High"),    13:("6–8","High"),
 },
}
