"""
Build the CA Intermediate personalised roadmap web app.

Steps:
  1. Run inter_gen.py -> generates plan_inter_g1/g2/both.json
  2. Inject JSON into inter_template.html -> site/inter-group1/index.html etc.

Usage:
    cd source
    python inter_build.py
"""
import os, re, subprocess, sys, json
from build_utils import get_yt_key, load_qbank

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)
YT_KEY = get_yt_key()

print("Generating CA Intermediate plans ...")
subprocess.run([sys.executable, "inter_gen.py"], check=True)
print("Done. JSON plans written.\n")

INTER_Q = load_qbank(
    "qbank_inter_aa_law.py",
    "qbank_inter_it_gst.py",
    "qbank_inter_cma_aud_fm_sm.py",
)
INTER_Q_JSON = json.dumps(INTER_Q, ensure_ascii=False, separators=(",", ":"))
print(f"Loaded {len(INTER_Q)} Inter question bank keys ({len(INTER_Q_JSON)//1024} KB)\n")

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


TPL = "inter_template.html"
print("Building CA Intermediate HTML pages ...")
page(TPL, "plan_inter_g1.json",   "Rank Road Inter Group I",    "inter-group1", "CA Intermediate Group I January 2027 day-wise personalised study tracker",   INTER_Q_JSON)
page(TPL, "plan_inter_g2.json",   "Rank Road Inter Group II",   "inter-group2", "CA Intermediate Group II January 2027 day-wise personalised study tracker",  INTER_Q_JSON)
page(TPL, "plan_inter_both.json", "Rank Road Inter Both Groups","inter-both",   "CA Intermediate both groups January 2027 day-wise personalised study tracker",INTER_Q_JSON)

print("\nCA Intermediate site built in ../site/inter-group1/, inter-group2/, inter-both/")
print("To update syllabus or exam dates:")
print("  1. Edit inter_data.py or inter_gen.py")
print("  2. Run: python inter_build.py")
print("  3. Redeploy ../site/ to Vercel")
