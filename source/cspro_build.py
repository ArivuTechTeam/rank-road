"""
Build the CS Professional roadmap web app.

Steps:
  1. Run cspro_gen.py  → generates plan_cspro_g1/g2/both.json + Excel timetables
  2. Inject each JSON into inter_template.html  → site/cs-professional-*/index.html

Usage:
    cd source
    python cspro_build.py

To update the syllabus or elective choice:
    1. Edit cs_professional_data.xlsx (Papers, Chapters, or Units sheet)
    2. Run:  python cspro_build.py
    3. The site/ folder is rebuilt — redeploy site/ to Vercel.
"""
import os, re, subprocess, sys, json
from build_utils import get_yt_key

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)
YT_KEY = get_yt_key()

print("Generating CS Professional plans from cs_professional_data.xlsx …")
subprocess.run([sys.executable, "cspro_gen.py"], check=True)
print("Done. JSON plans and Excel timetables written.\n")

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
    m = re.match(r"\s*(<title>.*?</title>)", body, re.S)
    t = m.group(1); body = body[m.end():]
    i = body.index('<div class="wrap">')
    os.makedirs(f"../site/{folder}", exist_ok=True)
    open(f"../site/{folder}/index.html", "w", encoding="utf-8").write(
        HEAD.format(desc=desc) + t + "\n" + body[:i] + "</head>\n<body>\n" + body[i:] + TAIL)
    size_kb = os.path.getsize(f"../site/{folder}/index.html") // 1024
    print(f"  -> site/{folder}/index.html  ({size_kb} KB)")


ns = {}
exec(open("qbank_cs_pro_cseet.py", encoding="utf-8").read(), ns)
all_q = ns.get("QUESTIONS", {})
cspro_only = {k: v for k, v in all_q.items() if k.startswith("CSPRO_")}
CSPRO_Q_JSON = json.dumps(cspro_only, ensure_ascii=False, separators=(",", ":"))
print(f"Loaded {len(cspro_only)} CS Pro question bank keys ({len(CSPRO_Q_JSON)//1024} KB)\n")

TPL = "inter_template.html"
print("Building CS Professional HTML pages …")
page(TPL, "plan_cspro_g1.json",   "Rank Road CS Pro Group I",    "cs-professional-group1", "CS Professional Group I June 2027 day-wise study tracker",   CSPRO_Q_JSON)
page(TPL, "plan_cspro_g2.json",   "Rank Road CS Pro Group II",   "cs-professional-group2", "CS Professional Group II June 2027 day-wise study tracker",   CSPRO_Q_JSON)
page(TPL, "plan_cspro_both.json", "Rank Road CS Pro Both Groups","cs-professional-both",   "CS Professional Both Groups June 2027 day-wise study tracker", CSPRO_Q_JSON)

print("\nCS Professional site built in ../site/")
print("Folders created:")
for f in ["cs-professional-group1", "cs-professional-group2", "cs-professional-both"]:
    print(f"  ../site/{f}/index.html")
print("\nNOTE: June 2027 exam dates are TENTATIVE. Verify at icsi.edu.")
print("\nTo update:")
print("  1. Edit source/cs_professional_data.xlsx")
print("  2. Run: python cspro_build.py")
print("  3. Redeploy ../site/ to Vercel")
