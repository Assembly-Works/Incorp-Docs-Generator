#!/usr/bin/env python3
"""Add the customer due diligence (CDD) clause required of a registered corporate service
provider (Corporate Service Providers Act 2024, in force 9 June 2025) to the engagement letters.

Pte Ltd letter (section A of the master pack / A - Engagement Letter.docx):
    two paragraphs appended under "2.  Responsibilities of the Client".
Sole-proprietorship letter (SP-A - Engagement Letter.docx):
    new section "5.  Customer Due Diligence" before "Acceptance of Terms" (renumbered to 6).

Idempotent: a document that already contains the clause is left alone.
Usage: python3 tools/update_engagement_cdd.py [--dry-run]
"""
import base64, io, re, sys, zipfile, html
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
DRY = "--dry-run" in sys.argv
MARK = "customer due diligence"

PTE_PARAS = [
    "Provide, before the engagement commences and whenever requested thereafter, the identification and "
    "verification documents and information that Assembly Works requires to carry out customer due diligence "
    "on the Company and on its directors, shareholders, beneficial owners and registrable controllers, as a "
    "corporate service provider registered with ACRA under the Corporate Service Providers Act 2024, and "
    "inform Assembly Works promptly of any change in those particulars or in the Company’s ownership, "
    "control or business activities.",
    "Acknowledge that Assembly Works may screen the Company and its related persons against sanctions, "
    "politically exposed person and adverse media sources; may decline to commence, or may suspend or "
    "terminate, the engagement where its due diligence cannot be completed to its satisfaction; and may be "
    "required by law to report certain matters to the authorities without notice to the Company.",
]
SP_HEADING = "5.  Customer Due Diligence"
SP_PARAS = [
    "Assembly Works is a corporate service provider registered with ACRA under the Corporate Service Providers "
    "Act 2024 and is required to carry out customer due diligence on the Business and its owner before the "
    "engagement commences and from time to time thereafter. The owner agrees to provide the identification and "
    "verification documents and information requested for that purpose and to inform Assembly Works promptly of "
    "any change in those particulars or in the Business’s activities.",
    "Assembly Works may screen the Business and its owner against sanctions, politically exposed person and "
    "adverse media sources; may decline to commence, or may suspend or terminate, the engagement where its due "
    "diligence cannot be completed to its satisfaction; and may be required by law to report certain matters to "
    "the authorities without notice to the Business.",
]

P_RE = re.compile(r'<w:p[ >].*?</w:p>', re.S)
def ptext(p): return html.unescape(''.join(re.findall(r'<w:t(?: [^>]*)?>(.*?)</w:t>', p, flags=re.S)))

def clone_with_text(p, text):
    """Reuse paragraph p's pPr and first run's rPr; replace all runs with one run of text."""
    ppr = re.search(r'<w:pPr>.*?</w:pPr>', p, flags=re.S)
    rpr = re.search(r'<w:rPr>.*?</w:rPr>', p, flags=re.S)
    head = re.match(r'<w:p[^>]*>', p).group(0)
    return (head + (ppr.group(0) if ppr else '') +
            f'<w:r>{rpr.group(0) if rpr else ""}<w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>')

def set_text(p, text):
    return clone_with_text(p, text)

def update_pte(xml):
    if MARK in xml.lower(): return xml, False
    paras = list(P_RE.finditer(xml))
    # anchor: the last client-responsibility line before "3.  Fees"
    i_fees = next(i for i, m in enumerate(paras) if ptext(m.group(0)).strip().startswith("3.  Fees"))
    anchor = paras[i_fees - 1]
    new = "".join(clone_with_text(anchor.group(0), t) for t in PTE_PARAS)
    return xml[:anchor.end()] + new + xml[anchor.end():], True

def update_sp(xml):
    if MARK in xml.lower(): return xml, False
    paras = list(P_RE.finditer(xml))
    i_fees = next(i for i, m in enumerate(paras) if ptext(m.group(0)).strip().startswith("4.  Fees"))
    i_acc = next(i for i, m in enumerate(paras) if ptext(m.group(0)).strip().startswith("5.  Acceptance of Terms"))
    heading_src, body_src = paras[i_fees].group(0), paras[i_fees + 1].group(0)
    new = clone_with_text(heading_src, SP_HEADING) + "".join(clone_with_text(body_src, t) for t in SP_PARAS)
    acc = paras[i_acc]
    renamed = set_text(acc.group(0), "6.  Acceptance of Terms")
    return xml[:acc.start()] + new + renamed + xml[acc.end():], True

def rewrite(path, fn):
    data = path.read_bytes()
    zin = zipfile.ZipFile(io.BytesIO(data))
    xml = zin.read("word/document.xml").decode("utf-8")
    xml, changed = fn(xml)
    print(f"{path.relative_to(ROOT)}: {'updated' if changed else 'already has clause'}")
    if DRY or not changed: return
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, xml.encode("utf-8") if item.filename == "word/document.xml" else zin.read(item.filename))
    path.write_bytes(out.getvalue())

def reembed(html_path, embeds):
    h = html_path.read_text(encoding="utf-8")
    for key, src in embeds.items():
        b64 = base64.b64encode((ROOT / src).read_bytes()).decode()
        pat = re.compile(r'("' + re.escape(key) + r'"\s*:\s*")[A-Za-z0-9+/=]+(")')
        h, n = pat.subn(lambda m: m.group(1) + b64 + m.group(2), h, count=1)
        print(f"{html_path.name}: {key} re-embedded x{n}")
    if not DRY: html_path.write_text(h, encoding="utf-8")

def main():
    for rel in ["Client Documents by Stage/AW Master Incorp Template Pack.docx", "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/A - Engagement Letter.docx",
                "Templates/AW Master Incorp Template Pack.docx"]:
        rewrite(ROOT / rel, update_pte)
    rewrite(ROOT / "Client Documents by Stage/Sole proprietorship/SP-A - Engagement Letter.docx", update_sp)
    reembed(ROOT / "Incorporation Docs Generator.html", {
        "A - Engagement Letter.docx": "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/A - Engagement Letter.docx",
        "SP-A - Engagement Letter.docx": "Client Documents by Stage/Sole proprietorship/SP-A - Engagement Letter.docx",
    })

if __name__ == "__main__":
    main()
