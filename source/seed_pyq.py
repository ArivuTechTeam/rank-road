"""
Seed script: upload all PYQ/MTP/RTP PDFs to Supabase storage bucket 'pyq'
and insert metadata rows into pyq_files table.

CA files  → Downloads/_catalogue_map.json  (2068 entries, files on disk)
CS files  → Downloads/_cs_batch1/2/3_map.json (829 entries, files on disk)

Usage:
    cd source
    python seed_pyq.py

Resumes safely: skips files already uploaded (checks storage_path in pyq_files).
"""
import os, json, re, sys, time
import urllib.request, urllib.parse, urllib.error

# Force UTF-8 output on Windows terminals
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DL   = os.path.join(ROOT, "Downloads")

# ── Load credentials from .env ────────────────────────────────────────────────
def load_env():
    env = {}
    path = os.path.join(ROOT, ".env")
    for line in open(path, encoding="utf-8"):
        line = line.strip()
        if "=" in line and not line.startswith("#"):
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    return env

ENV = load_env()
SB_URL = ENV["SUPABASE_URL"].rstrip("/")
SB_KEY = ENV["SUPABASE_SERVICE_KEY"]

HEADERS_JSON = {
    "apikey": SB_KEY,
    "Authorization": f"Bearer {SB_KEY}",
    "Content-Type": "application/json",
}

# ── Supabase helpers ──────────────────────────────────────────────────────────
def sb_get(path, params=None):
    url = SB_URL + path
    if params:
        url += "?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, headers=HEADERS_JSON)
    with urllib.request.urlopen(req) as r:
        return json.loads(r.read())

def sb_post(path, body):
    data = json.dumps(body).encode()
    req = urllib.request.Request(SB_URL + path, data=data, headers=HEADERS_JSON, method="POST")
    with urllib.request.urlopen(req) as r:
        return json.loads(r.read())

def sb_upload(storage_path, file_bytes, mime="application/pdf"):
    url = f"{SB_URL}/storage/v1/object/pyq/{urllib.parse.quote(storage_path)}"
    headers = {
        "apikey": SB_KEY,
        "Authorization": f"Bearer {SB_KEY}",
        "Content-Type": mime,
        "x-upsert": "false",   # don't overwrite existing
    }
    req = urllib.request.Request(url, data=file_bytes, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req) as r:
            return True, json.loads(r.read())
    except urllib.error.HTTPError as e:
        body = e.read().decode()
        if e.code == 400 and "already exists" in body:
            return "exists", {}
        return False, body

def sb_insert_row(row):
    data = json.dumps([row]).encode()
    headers = {**HEADERS_JSON, "Prefer": "resolution=ignore-duplicates"}
    req = urllib.request.Request(
        SB_URL + "/rest/v1/pyq_files",
        data=data, headers=headers, method="POST"
    )
    try:
        with urllib.request.urlopen(req) as r:
            return True
    except urllib.error.HTTPError as e:
        return False

# ── Metadata parsers ──────────────────────────────────────────────────────────
MONTH_MAP = {
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
    "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6,
    "jul": 7, "july": 7, "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}

def parse_month_year(text):
    text = text.lower()
    m = re.search(r'(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s_-]*(\d{4})', text)
    if m:
        return MONTH_MAP[m.group(1)[:3]], int(m.group(2))
    m = re.search(r'(\d{4})[\s_-]*(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)', text)
    if m:
        return MONTH_MAP[m.group(2)[:3]], int(m.group(1))
    m = re.search(r'(\d{4})', text)
    if m:
        return None, int(m.group(1))
    return None, None

def parse_doc_type(path):
    p = path.lower()
    if "rtp" in p:   return "RTP"
    if "mtp" in p:   return "MTP"
    if "pyq" in p or "question" in p or "qp" in p: return "PYQ"
    if "answer" in p or "ans" in p or "solution" in p: return "ANS"
    if "suggested" in p: return "ANS"
    return "PYQ"

def parse_course(path):
    p = path.lower().replace("\\", "/")
    if "foundation" in p: return "ca-foundation"
    if "inter" in p:      return "ca-inter"
    if "final" in p:      return "ca-final"
    if "cseet" in p:      return "cseet"
    if "executive" in p:  return "cs-executive"
    if "professional" in p: return "cs-professional"
    if p.startswith("cs/"): return "cs-executive"
    return "unknown"

def parse_subject(path):
    p = os.path.basename(path)
    p = re.sub(r'__[a-f0-9]{6}', '', p)
    p = re.sub(r'\.pdf$', '', p, flags=re.I)
    p = p.replace("_", " ").strip()
    return p[:120]

def parse_syllabus(path):
    p = path.lower().replace("\\", "/")
    if "2024" in p or "new scheme" in p: return "2024"
    if "2023" in p: return "2023"
    if "2022 syllabus" in p: return "2022"
    if "2017 syllabus" in p: return "2017"
    if "2017-2023" in p or "2017 - 2023" in p: return "old"
    if "2024 onwards" in p: return "2024"
    return None

def md5_from_path(path):
    # Extract md5 suffix from filename like __ce8002 -> ce8002
    m = re.search(r'__([a-f0-9]{5,8})(?:\.pdf)?$', path, re.I)
    return m.group(1) if m else None

def ca_storage_path(orig_path):
    # Normalize Windows backslashes, keep folder structure under ca/
    norm = orig_path.replace("\\", "/")
    return "ca/" + norm

def sanitize_key(s):
    # Replace characters Supabase storage rejects: em-dash, en-dash, &, #, etc.
    s = s.replace("—", "-").replace("–", "-").replace("&", "and").replace("#", "")
    s = re.sub(r'[^\w\s\-./()_]', '', s)
    s = re.sub(r' +', ' ', s).strip()
    return s

def cs_storage_path(folder, filename):
    norm = folder.replace("\\", "/").strip("/")
    return sanitize_key("cs/" + norm + "/" + filename)

# ── Fetch already-uploaded paths to allow resume ──────────────────────────────
def fetch_existing():
    existing = set()
    offset = 0
    limit = 1000
    while True:
        rows = sb_get("/rest/v1/pyq_files",
                      {"select": "storage_path", "limit": limit, "offset": offset})
        for r in rows:
            existing.add(r["storage_path"])
        if len(rows) < limit:
            break
        offset += limit
    return existing

# ── Main upload loop ──────────────────────────────────────────────────────────
def upload_file(disk_path, storage_path, orig_path, source_url=None, md5=None):
    with open(disk_path, "rb") as f:
        data = f.read()
    ok, resp = sb_upload(storage_path, data)
    if not ok:
        return f"error: {resp}"
    # ok == True (newly uploaded) or "exists" (already in storage) — insert row either way

    _, year = parse_month_year(orig_path)
    row = {
        "storage_path": storage_path,
        "filename": os.path.basename(orig_path),
        "course": parse_course(orig_path),
        "syllabus": parse_syllabus(orig_path),
        "doc_type": parse_doc_type(orig_path),
        "subject": parse_subject(orig_path),
        "period": str(year) if year else None,
        "file_hash": md5 or md5_from_path(orig_path),
        "source_url": source_url,
    }
    sb_insert_row(row)
    return "uploaded"

def main():
    print("Fetching already-uploaded paths …")
    existing = fetch_existing()
    print(f"  {len(existing)} already in DB, will skip those.\n")

    uploaded = skipped = errors = 0

    # ── CA files ──────────────────────────────────────────────────────────────
    cat = json.load(open(os.path.join(DL, "_catalogue_map.json"), encoding="utf-8"))
    total_ca = len(cat)
    print(f"CA files: {total_ca}")
    for i, (md5, (rel_path, _)) in enumerate(cat.items(), 1):
        storage_path = ca_storage_path(rel_path)
        if storage_path in existing:
            skipped += 1
            continue
        disk_path = os.path.join(DL, rel_path)
        if not os.path.exists(disk_path):
            print(f"  MISSING: {disk_path}")
            errors += 1
            continue
        result = upload_file(disk_path, storage_path, rel_path, md5=md5)
        if result == "uploaded":
            uploaded += 1
        elif result == "exists":
            skipped += 1
        else:
            print(f"  ERROR [{i}/{total_ca}] {rel_path}: {result}")
            errors += 1
        if i % 100 == 0:
            print(f"  CA progress: {i}/{total_ca}  uploaded={uploaded} skipped={skipped} errors={errors}")

    print(f"CA done. uploaded={uploaded} skipped={skipped} errors={errors}\n")

    # ── CS files ──────────────────────────────────────────────────────────────
    cs_items = []
    for batch in ["_cs_batch1_map.json", "_cs_batch2_map.json", "_cs_batch3_map.json"]:
        cs_items.extend(json.load(open(os.path.join(DL, batch), encoding="utf-8")))
    total_cs = len(cs_items)
    print(f"CS files: {total_cs}")
    cs_up = cs_sk = cs_err = 0
    for i, item in enumerate(cs_items, 1):
        folder   = item["folder"]
        filename = item["file"]
        source_url = item.get("url") or item.get("alt")
        storage_path = cs_storage_path(folder, filename)
        if storage_path in existing:
            cs_sk += 1
            continue
        disk_path = os.path.join(DL, folder, filename)
        if not os.path.exists(disk_path):
            print(f"  MISSING: {disk_path}")
            cs_err += 1
            continue
        orig_path = folder.replace("\\", "/") + "/" + filename
        result = upload_file(disk_path, storage_path, orig_path, source_url=source_url)
        if result == "uploaded":
            cs_up += 1
        elif result == "exists":
            cs_sk += 1
        else:
            print(f"  ERROR [{i}/{total_cs}] {filename}: {result}")
            cs_err += 1
        if i % 100 == 0:
            print(f"  CS progress: {i}/{total_cs}  uploaded={cs_up} skipped={cs_sk} errors={cs_err}")

    print(f"CS done. uploaded={cs_up} skipped={cs_sk} errors={cs_err}")
    print(f"\nAll done. Total uploaded={uploaded+cs_up}  skipped={skipped+cs_sk}  errors={errors+cs_err}")

if __name__ == "__main__":
    main()
