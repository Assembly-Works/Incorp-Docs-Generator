#!/usr/bin/env python3
"""Patch (6 Nov 2026): Client Information Forms as PDF — pdf.js embedded, column-aware text reader,
OCR fallback for scans. Runs on the output of patch_el.py (needs node_modules/pdfjs-dist, cif_labels_en.json, pdf_cif.js)."""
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
labels = open("cif_labels_en.json", encoding="utf-8").read()
reader = open("pdf_cif.js", encoding="utf-8").read()
rep("""<script>

/* ═══════════════════════════════════════════════════════════════════════════
   CLIENT INFORMATION FORM → INTAKE → AW CRM RECORD (added 4 Nov 2026)""",
    "<script>/* pdf.js 3.11.174 (Apache-2.0) — reads the text layer of a PDF Client Information Form */\n" + pdfjs + "\n</script>\n"
    "<script type=\"text/plain\" id=\"pdfjsWorkerSrc\">" + worker + "</script>\n"
    "<script>window.CIF_LABELS_EN=" + labels + ";</script>\n"
    "<script>\n" + reader + "\n</script>\n"
    """<script>

/* ═══════════════════════════════════════════════════════════════════════════
   CLIENT INFORMATION FORM → INTAKE → AW CRM RECORD (added 4 Nov 2026)""")
rep("""      <input id="cifFiles" type="file" multiple accept=".docx" onchange="readCifFiles(this)">""",
    """      <input id="cifFiles" type="file" multiple accept=".docx,.pdf" onchange="readCifFiles(this)">""")
rep("""Drop the completed CIFs here — the company form plus one Individual (or Corporate) form per director and shareholder, English or Chinese, in Word format. They are read in this browser; nothing is uploaded anywhere. Every value is listed beside the box it will fill <b>before</b> anything is filled, and filled boxes stay tinted green until someone edits them. A scanned PDF cannot be read — key it from the scan.""",
    """Drop the completed CIFs here — the company form plus one Individual (or Corporate) form per director and shareholder, English or Chinese, as Word or PDF. They are read in this browser; nothing is uploaded anywhere. Every value is listed beside the box it will fill <b>before</b> anything is filled, and filled boxes stay tinted green until someone edits them. A PDF saved from Word or filled in Acrobat reads fully; a scanned PDF is read by OCR (needs internet the first time) and its tick boxes cannot be read, so check those against the scan.""")
open(DST, "w", encoding="utf-8").write(s)
print("patched", len(s))
