"""
Build the CMA India roadmap web app (Foundation, Inter, Final).

Steps:
  1. Run cma_gen.py  -> plan_cma_*.json (11 plans) + Excel timetables in ../excel/
  2. Inject each JSON into inter_template.html -> site/<folder>/index.html

Usage:
    cd source
    python cma_build.py

To update the syllabus or exam dates:
    1. Edit cma_data.xlsx (Papers / Chapters / Units sheets), or re-run create_cma_excel.py
    2. Run:  python cma_build.py
    3. The site/ folders are rebuilt — redeploy site/.
"""
import os, re, subprocess, sys, json
from build_utils import get_yt_key, load_qbank

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)
YT_KEY = get_yt_key()

# ── Question banks ───────────────────────────────────────────────────────────
try:
    FND_Q = load_qbank("qbank_cma_foundation.py")
except FileNotFoundError:
    FND_Q = {}
FND_Q_JSON = json.dumps(FND_Q, ensure_ascii=False, separators=(',', ':'))
print(f"Loaded {len(FND_Q)} Foundation keys ({len(FND_Q_JSON)//1024} KB)")

INTER_Q = load_qbank("qbank_cma_inter.py")
INTER_Q_JSON = json.dumps(INTER_Q, ensure_ascii=False, separators=(',', ':'))
print(f"Loaded {len(INTER_Q)} Inter keys ({len(INTER_Q_JSON)//1024} KB)")

# ── 1. Generate JSON plans (also produces Excel timetables) ──────────────────
print("Generating CMA India plans from cma_data.xlsx …")
subprocess.run([sys.executable, "cma_gen.py"], check=True)
print("Done. JSON plans and Excel timetables written.\n")

# ── 2. HTML template injection ───────────────────────────────────────────────
HEAD = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="theme-color" content="#1F4E3D">
<meta name="description" content="{desc}">
<link rel="manifest" href="../manifest.webmanifest">
<link rel="icon" href="../assets/icon-192.png">
<link rel="apple-touch-icon" href="../assets/icon-192.png">
<style>
:root{{color-scheme:light;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}}
body{{margin:0;font:14px/1.5 system-ui,-apple-system,"Segoe UI",sans-serif}}
img{{max-width:100%}}[hidden]{{display:none!important}}
</style>
"""
TAIL = """
<script>if("serviceWorker" in navigator){addEventListener("load",()=>navigator.serviceWorker.register("../sw.js").catch(()=>{}));}</script>
</body>
</html>
"""

def page(tpl, plan_json, title, folder, desc, qbank_json="{}"):
    body = (open(tpl, encoding="utf-8").read()
              .replace("__TITLE__", title)
              .replace("__PLAN__", open(plan_json, encoding="utf-8").read())
              .replace("__QUESTIONS__", qbank_json)
              .replace("__YT_KEY__", YT_KEY))
    m    = re.match(r"\s*(<title>.*?</title>)", body, re.S)
    t    = m.group(1); body = body[m.end():]
    i    = body.index('<div class="wrap">')
    os.makedirs(f"../site/{folder}", exist_ok=True)
    open(f"../site/{folder}/index.html", "w", encoding="utf-8").write(
        HEAD.format(desc=desc) + t + "\n" + body[:i] + "</head>\n<body>\n" + body[i:] + TAIL)
    size_kb = os.path.getsize(f"../site/{folder}/index.html") // 1024
    print(f"  -> site/{folder}/index.html  ({size_kb} KB)")

# (plan id, page title, site folder, description)   — no CMA question bank yet: the quiz cards stay empty
PAGES = [
    ("cma-foundation",    "Rank Road CMA Foundation",              "cma-foundation",        "CMA Foundation June 2027 day-wise study tracker"),
    ("cma-inter-g1",      "Rank Road CMA Inter Group I",           "cma-inter-group1",      "CMA Inter Group I June 2027 day-wise study tracker"),
    ("cma-inter-g2",      "Rank Road CMA Inter Group II",          "cma-inter-group2",      "CMA Inter Group II June 2027 day-wise study tracker"),
    ("cma-inter-both",    "Rank Road CMA Inter Both Groups",       "cma-inter-both",        "CMA Inter Both Groups June 2027 day-wise study tracker"),
    ("cma-final-g3",      "Rank Road CMA Final Group III",         "cma-final-group3",      "CMA Final Group III June 2027 day-wise study tracker"),
]
for e, code in (("spmbv", "SPMBV"), ("rmbi", "RMBI"), ("ents", "ENTS")):
    PAGES.append((f"cma-final-g4-{e}",   f"Rank Road CMA Final Group IV ({code})",   f"cma-final-group4-{e}", f"CMA Final Group IV with {code} elective, June 2027 day-wise study tracker"))
    PAGES.append((f"cma-final-both-{e}", f"Rank Road CMA Final Both Groups ({code})", f"cma-final-both-{e}",  f"CMA Final Both Groups with {code} elective, June 2027 day-wise study tracker"))

TPL = "inter_template.html"
print("Building HTML pages …")

# Map each plan-id prefix to the right question-bank JSON
def _qbank_for(pid):
    if pid.startswith("cma-foundation"):
        return FND_Q_JSON
    if pid.startswith("cma-inter"):
        return INTER_Q_JSON
    return "{}"   # final pages – no question bank yet

for pid, title, folder, desc in PAGES:
    page(TPL, f"plan_{pid.replace('-', '_')}.json", title, folder, desc, _qbank_for(pid))

print(f"\nCMA India site built: {len(PAGES)} pages in ../site/")
print("To update the syllabus: edit cma_data.xlsx, run python cma_build.py, redeploy ../site/")
