#!/usr/bin/env python3
"""Patch (6 Nov 2026): the CIF importer reads PDFs — pdf.js embedded (legacy build 3.11.174 + worker as a
text block), the CIF label dictionary, the PDF reader module, OCR via Tesseract.js from the CDN for scans.
Runs on the output of patch_el.py."""
import sys, json
SRC, DST = sys.argv[1], sys.argv[2]
s = open(SRC, encoding="utf-8").read()
def rep(old, new, n=1):
    global s
    c = s.count(old)
    if c != n: raise SystemExit(f"expected {n} match, found {c}: {old[:90]!r}")
    s = s.replace(old, new)
pdfjs = open("node_modules/pdfjs-dist/legacy/build/pdf.min.js", encoding="utf-8").read()
worker = open("node_modules/pdfjs-dist/legacy/build/pdf.worker.min.js", encoding="utf-8").read()
assert "</script" not in pdfjs and "</script" not in worker
labels = open("cif_pdf_labels.json", encoding="utf-8").read()
mod = open("pdf_module.js", encoding="utf-8").read()
rep("""<script>window.CIF_LABELS_ZH=""",
"""<script>/* pdf.js 3.11.174 (Apache-2.0, Mozilla) — embedded so the generator stays a single offline file */
""" + pdfjs + """</script>
<script type="text/plain" id="pdfWorkerSrc">""" + worker + """</script>
<script>window.CIF_PDF_LABELS=""" + labels + """;</script>
<script>""" + mod + """</script>
<script>window.CIF_LABELS_ZH=""")
rep("""      <input id="cifFiles" type="file" multiple accept=".docx" onchange="readCifFiles(this)">""",
"""      <input id="cifFiles" type="file" multiple accept=".docx,.pdf" onchange="readCifFiles(this)">""")
rep("""Drop the completed CIFs here — the company form plus one Individual (or Corporate) form per director and shareholder, English or Chinese, in Word format. They are read in this browser; nothing is uploaded anywhere. Every value is listed beside the box it will fill <b>before</b> anything is filled, and filled boxes stay tinted green until someone edits them. A scanned PDF cannot be read — key it from the scan.""",
"""Drop the completed CIFs here — the company form plus one Individual (or Corporate) form per director and shareholder, English or Chinese, as Word files or PDFs. They are read in this browser; nothing is uploaded anywhere. Every value is listed beside the box it will fill <b>before</b> anything is filled, and filled boxes stay tinted green until someone edits them. A PDF exported or printed from Word reads cleanly; a <b>scanned</b> PDF goes through OCR (needs the internet the first time) and every value from it must be checked against the scan — ticks and handwriting do not read reliably.""")
open(DST, "w", encoding="utf-8").write(s)
print("patched", len(s))
