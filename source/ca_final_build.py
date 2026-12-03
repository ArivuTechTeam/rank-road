"""
Build CA Final personalised roadmap web pages.

Steps:
  1. Run ca_final_gen.py -> generates plan_ca_final_{g1,g2,both}.json + Excel
  2. Inject each JSON into inter_template.html -> site/ca-final-{group1,group2,both}/index.html

Usage:
    cd source
    python ca_final_build.py

To update syllabus or exam dates:
    1. Edit Claude outputs/CA_Final_Data_Dec2026.xlsx
    2. Run: python ca_final_build.py
    3. The site/ca-final-* folders are rebuilt -- redeploy site/ to Vercel.
"""
import os, re, subprocess, sys, json
from build_utils import get_yt_key

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)
YT_KEY = get_yt_key()

print("Generating CA Final plans from CA_Final_Data_Dec2026.xlsx ...")
subprocess.run([sys.executable, "ca_final_gen.py"], check=True)
print("Done. JSON plans and Excel timetables written.\n")

HEAD = """<!doctype html>
<html lang="en" data-theme="light">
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
body{{margin:0;font:14px/1.5 system-ui,-apple-system,"Segoe UI",sans-serif;background:#F3F6F2!important;color:#000!important}}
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


def load_qbank(*files):
    merged = {}
    for f in files:
        ns = {}
        exec(open(f, encoding="utf-8").read(), ns)
        merged.update(ns.get("QUESTIONS", {}))
    return merged

FINAL_Q = load_qbank(
    "qbank_final_fr_part1.py",
    "qbank_final_fr_part2.py",
    "qbank_final_afm.py",
    "qbank_final_faud.py",
    "qbank_final_dt.py",
    "qbank_final_idt_ibs.py",
)
FINAL_Q_JSON = json.dumps(FINAL_Q, ensure_ascii=False, separators=(",", ":"))
print(f"Loaded {len(FINAL_Q)} CA Final question bank keys ({len(FINAL_Q_JSON)//1024} KB)\n")

TPL = "inter_template.html"
PAGES = [
    ("plan_ca_final_g1.json",   "CA Final Group 1",       "ca-final-group1",
     "CA Final Group 1 (FR, AFM, AUD) day-wise personalised study tracker for May 2027"),
    ("plan_ca_final_g2.json",   "CA Final Group 2",       "ca-final-group2",
     "CA Final Group 2 (DT, IDT, IBS) day-wise personalised study tracker for May 2027"),
    ("plan_ca_final_both.json", "CA Final Both Groups",   "ca-final-both",
     "CA Final Both Groups day-wise personalised study tracker for May 2027"),
]

print("Building CA Final HTML pages ...")
for plan, title, folder, desc in PAGES:
    page(TPL, plan, title, folder, desc, FINAL_Q_JSON)

print("\nCA Final site built in ../site/ca-final-*/")
print("To update syllabus or exam dates:")
print("  1. Edit Claude outputs/CA_Final_Data_Dec2026.xlsx")
print("  2. Run: python ca_final_build.py")
print("  3. Redeploy ../site/ to Vercel")
