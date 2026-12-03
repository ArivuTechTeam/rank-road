"""
Build the CSEET roadmap web app.

Steps:
  1. Run cseet_gen.py  → generates plan_cseet.json + Excel timetable
  2. Inject JSON into inter_template.html  → site/cseet/index.html

Usage:
    cd source
    python cseet_build.py

To update the syllabus:
    1. Edit cseet_data.xlsx (Papers, Chapters, or Units sheet)
    2. Run:  python cseet_build.py
    3. The site/ folder is rebuilt — redeploy site/ to Vercel.
"""
import os, re, subprocess, sys, json
from build_utils import get_yt_key

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)
YT_KEY = get_yt_key()

print("Generating CSEET plan from cseet_data.xlsx …")
subprocess.run([sys.executable, "cseet_gen.py"], check=True)
print("Done. JSON plan and Excel timetable written.\n")

ns = {}
exec(open("qbank_cs_pro_cseet.py", encoding="utf-8").read(), ns)
all_q = ns.get("QUESTIONS", {})
cseet_only = {k: v for k, v in all_q.items() if k.startswith("CSEET_")}
CSEET_Q_JSON = json.dumps(cseet_only, ensure_ascii=False, separators=(",", ":"))
print(f"Loaded {len(cseet_only)} CSEET question bank keys ({len(CSEET_Q_JSON)//1024} KB)\n")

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


TPL = "inter_template.html"
print("Building CSEET HTML page …")
page(TPL, "plan_cseet.json", "Rank Road CSEET Feb 2027", "cseet", "CSEET February 2027 day-wise study tracker", CSEET_Q_JSON)

print("\nCSEET site built in ../site/cseet/")
print("To update syllabus:")
print("  1. Edit source/cseet_data.xlsx")
print("  2. Run: python cseet_build.py")
print("  3. Redeploy ../site/ to Vercel")
