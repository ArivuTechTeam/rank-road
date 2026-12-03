"""
Reads Claude outputs/CA_Foundation_Data_Dec2026.xlsx.
Same interface as cs_data_loader.py.
"""
import os, datetime
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(HERE, "..", "Claude outputs", "CA_Foundation_Data_Dec2026.xlsx")


def _load():
    wb = load_workbook(XLSX, read_only=True, data_only=True)

    # --- Subjects ---
    subjects = {}
    for row in wb["Subjects"].iter_rows(min_row=2, values_only=True):
        code, name, paper_label, font_hex, fill_hex = row[:5]
        if not code:
            continue
        subjects[str(code)] = (str(name), str(paper_label), str(font_hex), str(fill_hex))

    # --- Papers ---
    # Columns: Paper Code, Paper Name, Group, Marks, Duration, Exam Date
    papers = {}
    paper_order = ["Acc", "Law", "QA", "Eco"]  # canonical paper numbers
    for row in wb["Papers"].iter_rows(min_row=2, values_only=True):
        code, name, group, marks, duration, exam_date_raw = row[:6]
        if not code or code not in paper_order:
            continue
        if isinstance(exam_date_raw, datetime.datetime):
            exam_date = exam_date_raw.date()
        elif isinstance(exam_date_raw, datetime.date):
            exam_date = exam_date_raw
        else:
            exam_date = datetime.date.fromisoformat(str(exam_date_raw).strip())
        paper_no = paper_order.index(str(code)) + 1
        papers[str(code)] = (str(name), paper_no, exam_date)

    # --- Chapters ---
    ch_meta = {}
    for row in wb["Chapters"].iter_rows(min_row=2, values_only=True):
        ch_key, sub_key, ch_no, ch_name, marks, priority = row[:6]
        if not ch_key or ch_no is None:
            continue
        ch_meta[str(ch_key)] = (str(sub_key), int(ch_no), str(ch_name),
                                str(marks), str(priority))

    # --- Units ---
    ch_units = {}
    for row in wb["Units"].iter_rows(min_row=2, values_only=True):
        ch_key, sub_key, ch_no, unit_no, desc, hours = row[:6]
        if not ch_key or hours is None:
            continue
        ch_key = str(ch_key)
        ch_units.setdefault(ch_key, []).append((str(desc), float(hours)))

    # --- Upcoming Attempts ---
    # Columns: Attempt Id, Label, Confirmed, Source/Status, Acc, Law, QA, Eco,
    #          defaultStart, Reg Deadline, Exam Form Window, Notes
    attempts = []
    for row in wb["Upcoming Attempts"].iter_rows(min_row=2, values_only=True):
        attempt_id, label, confirmed = row[0], row[1], row[2]
        if not attempt_id or not label:
            continue
        # col 4-7 = Acc/Law/QA/Eco exam dates; col 8 = defaultStart
        exam_dates = {}
        for sub_code, col in [("Acc", 4), ("Law", 5), ("QA", 6), ("Eco", 7)]:
            d = row[col]
            if isinstance(d, datetime.datetime):
                d = d.date()
            elif isinstance(d, datetime.date):
                pass
            elif d:
                try:
                    d = datetime.date.fromisoformat(str(d).strip())
                except ValueError:
                    d = None
            exam_dates[sub_code] = d
        default_start = row[8]
        if isinstance(default_start, datetime.datetime):
            default_start = default_start.date()
        elif isinstance(default_start, datetime.date):
            pass
        elif default_start:
            try:
                default_start = datetime.date.fromisoformat(str(default_start).strip())
            except ValueError:
                default_start = None
        attempts.append({
            "id": str(attempt_id),
            "label": str(label),
            "confirmed": str(confirmed).strip().upper() == "Y",
            "exam_dates": exam_dates,
            "default_start": default_start,
        })

    # --- Roadmap Inputs ---
    roadmap = {}
    for row in wb["Roadmap Inputs"].iter_rows(min_row=2, values_only=True):
        key, value = row[0], row[1]
        if not key:
            continue
        roadmap[str(key).strip()] = value

    wb.close()

    # Build ch_by_sub and imp_by_sub
    ch_by_sub = {}
    imp_by_sub = {}
    for ch_key, (sub_key, ch_no, ch_name, marks, priority) in ch_meta.items():
        ch_by_sub.setdefault(sub_key, []).append((ch_no, ch_name, ch_units.get(ch_key, [])))
        imp_by_sub.setdefault(sub_key, {})[ch_no] = (marks, priority)

    for sub in ch_by_sub:
        ch_by_sub[sub].sort(key=lambda x: x[0])

    return subjects, papers, attempts, ch_by_sub, imp_by_sub, roadmap


SUBJECTS, PAPERS, ATTEMPTS, CH, IMP, ROADMAP = _load()


if __name__ == "__main__":
    print("Subjects:", list(SUBJECTS))
    print("Papers:  ", {k: (v[0], v[2]) for k, v in PAPERS.items()})
    for s, chs in CH.items():
        total_h = sum(h for _, _, us in chs for _, h in us)
        print(f"  {s}: {len(chs)} chapters, {total_h:.1f}h")
    total = sum(h for chs in CH.values() for _, _, us in chs for _, h in us)
    print(f"Total hours: {total:.1f}")
    print("Attempts:", [(a["id"], a["label"], a["confirmed"]) for a in ATTEMPTS])
    print("Roadmap keys:", list(ROADMAP.keys()))
