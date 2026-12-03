"""
Reads cs_professional_data.xlsx — same interface as cs_data_loader.py.
"""
import os, datetime
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(HERE, "cs_professional_data.xlsx")


def _load():
    wb = load_workbook(XLSX, read_only=True, data_only=True)

    subjects = {}
    for row in wb["Subjects"].iter_rows(min_row=2, values_only=True):
        code, name, paper_label, font_hex, fill_hex = row[:5]
        if not code:
            continue
        subjects[code] = (str(name), str(paper_label), str(font_hex), str(fill_hex))

    papers = {}
    group_map = {}
    for row in wb["Papers"].iter_rows(min_row=2, values_only=True):
        code, name, group, marks, duration, exam_date_raw = row[:6]
        if not code:
            continue
        if isinstance(exam_date_raw, datetime.datetime):
            exam_date = exam_date_raw.date()
        elif isinstance(exam_date_raw, datetime.date):
            exam_date = exam_date_raw
        else:
            exam_date = datetime.date.fromisoformat(str(exam_date_raw).strip())
        papers[code] = (str(name), [code], exam_date)
        group_map[code] = str(group)

    ch_meta = {}
    for row in wb["Chapters"].iter_rows(min_row=2, values_only=True):
        ch_key, sub_key, ch_no, ch_name, marks, priority, part = row[:7]
        if not ch_key:
            continue
        ch_meta[str(ch_key)] = (str(sub_key), int(ch_no), str(ch_name),
                                str(marks), str(priority))

    ch_units = {}
    for row in wb["Units"].iter_rows(min_row=2, values_only=True):
        ch_key, sub_key, ch_no, unit_no, desc, hours = row[:6]
        if not ch_key:
            continue
        ch_key = str(ch_key)
        ch_units.setdefault(ch_key, []).append((str(desc), float(hours)))

    wb.close()

    ch_by_sub = {}
    imp_by_sub = {}
    for ch_key, (sub_key, ch_no, ch_name, marks, priority) in ch_meta.items():
        ch_by_sub.setdefault(sub_key, []).append((ch_no, ch_name, ch_units.get(ch_key, [])))
        imp_by_sub.setdefault(sub_key, {})[ch_no] = (marks, priority)

    for sub in ch_by_sub:
        ch_by_sub[sub].sort(key=lambda x: x[0])

    return subjects, papers, group_map, ch_by_sub, imp_by_sub


SUBJECTS, PAPERS, GROUP_MAP, CH, IMP = _load()


if __name__ == "__main__":
    print("Subjects:", list(SUBJECTS))
    print("Papers:  ", list(PAPERS))
    for s, chs in CH.items():
        total_h = sum(h for _, _, us in chs for _, h in us)
        print(f"  {s}: {len(chs)} chapters, {total_h:.1f}h")
    total = sum(h for chs in CH.values() for _, _, us in chs for _, h in us)
    print(f"Total hours: {total:.1f}")
