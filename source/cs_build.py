"""
Build the CS Executive roadmap web app.

Steps:
  1. Run cs_gen.py  → generates plan_cs_g1/g2/both.json + Excel timetables
  2. Inject each JSON into inter_template.html  → site/cs-executive-*/index.html

Usage:
    cd source
    python cs_build.py

To update the syllabus:
    1. Edit cs_executive_data.xlsx (Papers, Chapters, or Units sheet)
    2. Run:  python cs_build.py
    3. The site/ folder is rebuilt — redeploy site/ to Vercel.
"""
import os, re, subprocess, sys, json
from build_utils import get_yt_key

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)
YT_KEY = get_yt_key()

# ── 1. Generate JSON plans (also produces Excel timetables) ──────────────────
print("Generating CS Executive plans from cs_executive_data.xlsx …")
subprocess.run([sys.executable, "cs_gen.py"], check=True)
print("Done. JSON plans and Excel timetables written.\n")

ns = {}
exec(open("qbank_cs_executive.py", encoding="utf-8").read(), ns)
CS_EXEC_Q_JSON = json.dumps(ns.get("QUESTIONS", {}), ensure_ascii=False, separators=(",", ":"))
print(f"Loaded {len(ns.get('QUESTIONS',{}))} CS Executive question bank keys ({len(CS_EXEC_Q_JSON)//1024} KB)\n")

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

TPL = "inter_template.html"
print("Building HTML pages …")
page(TPL, "plan_cs_g1.json",   "Rank Road CS Exec Group I",    "cs-executive-group1", "CS Executive Group I June 2027 day-wise study tracker",    CS_EXEC_Q_JSON)
page(TPL, "plan_cs_g2.json",   "Rank Road CS Exec Group II",   "cs-executive-group2", "CS Executive Group II June 2027 day-wise study tracker",   CS_EXEC_Q_JSON)
page(TPL, "plan_cs_both.json", "Rank Road CS Exec Both Groups","cs-executive-both",   "CS Executive Both Groups June 2027 day-wise study tracker", CS_EXEC_Q_JSON)

print("\nCS Executive site built in ../site/")
print("Folders created:")
for f in ["cs-executive-group1", "cs-executive-group2", "cs-executive-both"]:
    print(f"  ../site/{f}/index.html")
print("\nTo update syllabus:")
print("  1. Edit source/cs_executive_data.xlsx")
print("  2. Run: python cs_build.py")
print("  3. Redeploy ../site/ to Vercel")
