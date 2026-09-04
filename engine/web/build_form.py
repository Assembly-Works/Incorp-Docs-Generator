#!/usr/bin/env python3
"""
Build the self-contained Incorporation Intake Form.

Reads the pristine UI (form_ui.html), strips the old JSON-handoff flow, and
inlines JSZip + the base64-embedded .docx templates + the browser engine so
clicking "Generate documents" produces the full pack entirely client-side.

Run:  python3 build_form.py
Output: ../../Incorporation Intake Form.html
"""
import base64, glob, json, os, re

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", ".."))
UI   = os.path.join(HERE, "form_ui.html")
JSZIP = os.path.join(HERE, "jszip.min.js")
ENGINE = os.path.join(HERE, "browser_engine.js")
TPL_DIR = os.path.join(ROOT, "Templates", "_web")
OUT = os.path.join(ROOT, "Incorporation Intake Form.html")

html = open(UI, encoding="utf-8").read()

# 1) swap the actions bar
old_actions = re.search(r'<div class="actions">.*?</div>', html, re.S).group(0)
new_actions = (
'<div class="actions">\n'
'  <span class="meta" id="genstatus">Reference no. assigned automatically · the full pack downloads as a zip</span>\n'
'  <button class="ghost" onclick="loadSample()">Load sample</button>\n'
'  <button class="primary" id="genbtn" onclick="generatePack()">Generate documents ▸</button>\n'
'</div>')
html = html.replace(old_actions, new_actions)

# 2) remove the old <dialog> block
html = re.sub(r'<dialog id="dlg">.*?</dialog>\s*', '', html, flags=re.S)

# 3) remove old generate()/copyJSON()/downloadJSON()
html = re.sub(r'\nfunction generate\(\)\{.*?\nfunction downloadJSON\(\)\{.*?\n\}\n', '\n', html, flags=re.S)

# 4) build inline blobs
jszip = open(JSZIP, encoding="utf-8").read()
engine = open(ENGINE, encoding="utf-8").read()
templates = {}
for f in sorted(glob.glob(os.path.join(TPL_DIR, "*.docx"))):
    templates[os.path.basename(f)] = base64.b64encode(open(f, "rb").read()).decode("ascii")

blob = (
"\n<!--ENGINE START-->\n"
"<script>\n" + jszip + "\n</script>\n"
"<script>window.TEMPLATES=" + json.dumps(templates) + ";</script>\n"
"<script>\n" + engine + "\n</script>\n"
"<!--ENGINE END-->\n"
)

html = html.replace("</body>", blob + "</body>")

open(OUT, "w", encoding="utf-8").write(html)
kb = os.path.getsize(OUT) / 1024
print(f"Built {OUT}")
print(f"  templates embedded: {len(templates)}")
print(f"  final size: {kb:.0f} KB")
