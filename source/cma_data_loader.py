"""
Reads cma_data.xlsx (all CMA India papers) and returns the same structures as cs_data_loader.py.

Exports:
    SUBJECTS  dict[code -> (name, paper_label, font_hex, fill_hex)]
    PAPERS    dict[code -> (label, [subject_codes], base exam_date)]
    GROUP_MAP dict[code -> "Foundation" | "Inter G1" | "Inter G2" | "Final G3" | "Final G4" | "Final G4 Elective"]
    PAPER_NO  dict[code -> "1".."20C"]
    SECTIONS  dict[code -> section-weight text]
    CH        dict[code -> [(no, name, [(desc, hours), ...]), ...]]
    IMP       dict[code -> {ch_no: (marks_text, priority)}]
"""
import os, datetime
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(HERE, "cma_data.xlsx")


def _load():
    wb = load_workbook(XLSX, read_only=True, data_only=True)
    subjects = {}
    for row in wb["Subjects"].iter_rows(min_row=2, values_only=True):
        code, name, label, fh, fl = row[:5]
        if code: subjects[code] = (str(name), str(label), str(fh), str(fl))
    papers, group_map, paper_no, sections = {}, {}, {}, {}
    for row in wb["Papers"].iter_rows(min_row=2, values_only=True):
        code, name, group, marks, dur, raw = row[:6]
        if not code: continue
        if isinstance(raw, datetime.datetime): d = raw.date()
        elif isinstance(raw, datetime.date): d = raw
        else: d = datetime.date.fromisoformat(str(raw).strip())
        papers[code] = (str(name), [code], d)
        group_map[code] = str(group)
        paper_no[code] = str(row[6]) if len(row) > 6 and row[6] is not None else ""
        sections[code] = str(row[8]) if len(row) > 8 and row[8] is not None else ""
    meta = {}
    for row in wb["Chapters"].iter_rows(min_row=2, values_only=True):
        key, sub, no, name, marks, prio = row[:6]
        if key: meta[str(key)] = (str(sub), int(no), str(name), str(marks), str(prio))
    units = {}
    for row in wb["Units"].iter_rows(min_row=2, values_only=True):
        key, sub, no, uno, desc, hrs = row[:6]
        if key: units.setdefault(str(key), []).append((str(desc), float(hrs)))
    wb.close()
    ch, imp = {}, {}
    for key, (sub, no, name, marks, prio) in meta.items():
        ch.setdefault(sub, []).append((no, name, units.get(key, [])))
        imp.setdefault(sub, {})[no] = (marks, prio)
    for s in ch: ch[s].sort(key=lambda x: x[0])
    return subjects, papers, group_map, paper_no, sections, ch, imp


SUBJECTS, PAPERS, GROUP_MAP, PAPER_NO, SECTIONS, CH, IMP = _load()

if __name__ == "__main__":
    tot = 0
    for s, chs in CH.items():
        h = sum(x for _, _, us in chs for _, x in us); tot += h
        n = sum(len(us) for _, _, us in chs)
        print(f"  {s:6} {GROUP_MAP[s]:18} {len(chs):3} modules {n:4} units {h:6.1f} h  exam {PAPERS[s][2]}")
    print("Total hours:", round(tot, 1))
