"""
Reads CA_Final_Data_Dec2026.xlsx and returns the same data structures
as cs_data_loader.py so ca_final_gen.py can use them without change.

Exports:
    SUBJECTS  dict[code -> (name, paper_label, font_hex, fill_hex)]
    PAPERS    dict[code -> (label, [subject_codes], exam_date)]
    ATTEMPTS  list of dicts with id, label, confirmed, dates, defaultStart
    CH        dict[subject_code -> [(no, name, [(desc, hours), ...]), ...]]
    IMP       dict[subject_code -> {ch_no: (marks_range, priority)}]
    GROUP_MAP dict[paper_code -> "Group 1" | "Group 2"]
"""
import os, datetime
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(HERE, "..", "Claude outputs", "CA_Final_Data_Dec2026.xlsx")

PAPER_ORDER = ["FR", "AFM", "AUD", "DT", "IDT", "IBS"]


def _load():
    wb = load_workbook(XLSX, read_only=True, data_only=True)

    # ── Subjects ──────────────────────────────────────────────────────────────
    subjects = {}
    for row in wb["Subjects"].iter_rows(min_row=2, values_only=True):
        code, name, paper_label, font_hex, fill_hex = row[:5]
        if not code:
            continue
        subjects[code] = (str(name), str(paper_label), str(font_hex), str(fill_hex))

    # ── Papers ────────────────────────────────────────────────────────────────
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

    # ── Upcoming Attempts ─────────────────────────────────────────────────────
    attempts = []
    for row in wb["Upcoming Attempts"].iter_rows(min_row=2, values_only=True):
        att_id = row[0]
        if not att_id or not isinstance(att_id, str):
            continue
        # skip note rows — real attempt IDs are short codes like may27, nov26
        if len(att_id) > 20:
            continue
        label, status = str(row[1]), str(row[2])
        confirmed = "ESTIMATE" not in status and "HELD" not in status

        def to_date(v):
            if isinstance(v, datetime.datetime): return v.date()
            if isinstance(v, datetime.date): return v
            if v: return datetime.date.fromisoformat(str(v).strip())
            return None

        dates = {}
        for i, code in enumerate(PAPER_ORDER):
            d = to_date(row[3 + i])
            if d:
                dates[code] = d.isoformat()

        ds_raw = row[11]
        default_start = to_date(ds_raw).isoformat() if ds_raw else None

        attempts.append({
            "id": att_id,
            "label": label,
            "confirmed": confirmed,
            "dates": dates,
            "defaultStart": default_start,
            # restudy DT for may27 and nov27 (Income-tax Act 2025 change)
            "restudy": ["DT"] if att_id in ("may27", "nov27") else [],
        })

    wb.close()

    # ── Chapters ──────────────────────────────────────────────────────────────
    wb2 = load_workbook(XLSX, read_only=True, data_only=True)
    ch_meta = {}
    for row in wb2["Chapters"].iter_rows(min_row=2, values_only=True):
        ch_key, sub_key, ch_no, ch_name, marks, priority, part = row[:7]
        if not ch_key or ch_no is None:
            continue
        ch_meta[str(ch_key)] = (str(sub_key), int(ch_no), str(ch_name),
                                str(marks) if marks else "—", str(priority))

    # ── Units ─────────────────────────────────────────────────────────────────
    ch_units = {}
    for row in wb2["Units"].iter_rows(min_row=2, values_only=True):
        ch_key, sub_key, ch_no, unit_no, desc, hours = row[:6]
        if not ch_key or hours is None:
            continue
        ch_units.setdefault(str(ch_key), []).append((str(desc), float(hours)))

    wb2.close()

    # ── Assemble CH and IMP ───────────────────────────────────────────────────
    ch_by_sub, imp_by_sub = {}, {}
    for ch_key, (sub_key, ch_no, ch_name, marks, priority) in ch_meta.items():
        ch_by_sub.setdefault(sub_key, []).append(
            (ch_no, ch_name, ch_units.get(ch_key, [])))
        imp_by_sub.setdefault(sub_key, {})[ch_no] = (marks, priority)

    for sub in ch_by_sub:
        ch_by_sub[sub].sort(key=lambda x: x[0])

    return subjects, papers, group_map, attempts, ch_by_sub, imp_by_sub


SUBJECTS, PAPERS, GROUP_MAP, ATTEMPTS, CH, IMP = _load()


if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding="utf-8")
    print("Subjects:", list(SUBJECTS))
    print("Papers:  ", list(PAPERS))
    print("Groups:  ", GROUP_MAP)
    print("Attempts:", [(a["id"], a["label"], a["confirmed"]) for a in ATTEMPTS])
    for s, chs in CH.items():
        total_h = sum(h for _, _, us in chs for _, h in us)
        print(f"  {s}: {len(chs)} chapters, {total_h:.1f}h")
    total = sum(h for chs in CH.values() for _, _, us in chs for _, h in us)
    print(f"Total hours: {total:.1f}")
