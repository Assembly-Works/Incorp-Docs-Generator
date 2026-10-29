#!/usr/bin/env python3
"""Split each bilingual Client Information Form into an English-only and a Chinese-only form.

Joey's rule (29 Oct 2026): the CIFs must not be bilingual — separate them out.

For every paragraph: a paragraph that is only Chinese is dropped from the EN form and kept in
the ZH form; a paragraph that is only English is kept in EN and dropped from ZH; a mixed
paragraph (checkbox options, section headings, the title) is kept in both with the other
language's words removed. Acronyms, product names and the firm's name survive in the Chinese
form. A cell is never left without a paragraph.

Also writes tools/cif_labels_zh.json — Chinese label → English label — so tools/cif_to_crm.py
can read a completed Chinese form with the same mapping.

Usage: python3 tools/split_cif_languages.py [--dry-run]
Reads the bilingual masters in "1 - Onboarding and KYC/_bilingual masters/" and writes "<name> (EN).docx" /
"(ZH).docx" into the stage folders (New Incorporation goes to stage 1 as the client-facing form; the rest of
the full set to "Full (Artemis, internal)/"). Run tools/apply_house_style.py on
the outputs afterwards. Masters are left alone.
"""
import io, json, re, sys, zipfile, html
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
DRY = "--dry-run" in sys.argv

S1 = "Client Documents by Stage/1 - Onboarding and KYC (before anything else)"
EX = "Client Documents by Stage/Existing company taking up our services"
M = f"{S1}/_bilingual masters"
# (bilingual master, output folder)
SOURCES = [
    (f"{M}/CIF - Individual.docx", S1),
    (f"{M}/CIF - Overseas Corporate Shareholder.docx", S1),
    (f"{M}/CIF - Local Company (Existing Company).docx", EX),
    (f"{M}/Full (Artemis)/CIF - Local Company (New Incorporation).docx", S1),
    (f"{M}/Full (Artemis)/CIF - Individual.docx", f"{S1}/Full (Artemis, internal)"),
    (f"{M}/Full (Artemis)/CIF - Local Company (Existing Company).docx", f"{S1}/Full (Artemis, internal)"),
    (f"{M}/Full (Artemis)/CIF - Overseas Corporate Shareholder.docx", f"{S1}/Full (Artemis, internal)"),
]

CJK = re.compile(r'[　-〿㐀-䶿一-鿿＀-￯—]')  # incl. ／（） and —
LATIN_WORD = re.compile(r"[A-Za-z][A-Za-z'’.&/-]*")
KEEP_IN_ZH = {"Assembly", "Works", "Artemis", "Cynopsis", "ACRA", "MAS", "IRAS", "CAD", "CPIB", "MOM", "KYC", "AML",
              "CDD", "PEP", "UBO", "UEN", "NRIC", "FIN", "EP", "SP", "WP", "DP", "LTVP", "PR", "FATCA", "CRS", "TIN",
              "GIIN", "SSIC", "OFAC", "UN", "EU", "UK", "HMT", "SGD", "USD", "RM", "AW", "CIF", "FYE", "NFE", "FFI",
              "L2", "L3", "SSN", "US", "DPR", "DR", "e.g.", "BizFile", "RORC", "ID", "No.", "AGM", "CEO", "MD", "p.a.",
              "DPRK", "HK", "BVI", "LLC", "Ltd", "Pte", "Cap", "Sdn", "Bhd", "Inc", "GmbH", "SA", "AG", "PLC",
              "ARTEMIS", "ASSEMBLY", "WORKS"}

P_RE = re.compile(r'<w:p[ >].*?</w:p>|<w:p/>', re.S)
T_RE = re.compile(r'<w:t(?: [^>]*)?>(.*?)</w:t>', re.S)
TC_RE = re.compile(r'<w:tc>.*?</w:tc>', re.S)

def ptext(p): return html.unescape(''.join(T_RE.findall(p)))
def has_cjk(s): return bool(re.search(r'[㐀-䶿一-鿿]', s))
def has_latin(s): return bool(re.search(r'[A-Za-z]{2,}', s))

def classify(t):
    """'zh' = Chinese text (any Latin is acronyms / names only), 'en' = no Chinese, 'mixed' = both."""
    cjk = len(re.findall(r'[\u3400-\u4dbf\u4e00-\u9fff]', t))
    lat = sum(len(w) for w in re.findall(r"[A-Za-z][A-Za-z'’.&-]*", t) if w not in KEEP_IN_ZH)
    if cjk and not lat: return 'zh'
    if not cjk: return 'en'
    return 'mixed'

def to_en(s):
    s = re.sub(r'[　-〿㐀-䶿一-鿿＀-￯]', '', s)
    s = re.sub(r'\s*[—]\s*$', '', s)
    return re.sub(r'[ \t]{2,}', '  ', s).strip()

def to_zh(s):
    s = re.sub(r'\bSECTION\s+([A-Z])\b\s*', r'第\1部分  ', s)
    s = re.sub(r'\bSECTION\b\s*', '', s)
    def drop(m):
        w = m.group(0)
        if m.start() > 0 and s[m.start() - 1] == '第': return w
        return w if w in KEEP_IN_ZH else ''
    s = LATIN_WORD.sub(drop, s)
    s = re.sub(r'\s*/\s*(?=[一-鿿])', '／', s)
    s = re.sub(r'\(\s*\)', '', s)
    s = re.sub(r'☐\s+', '☐ ', s)
    s = re.sub(r'^[\u3000\s]+', '', s)
    s = re.sub(r'[ \t]{2,}', '  ', s)
    s = re.sub(r'\s+([，。；：）])', r'\1', s)
    return s.strip(' \t—-:：')

def set_ptext(p, text):
    """Replace the paragraph's runs with one run (first run's rPr kept) carrying `text`."""
    rpr = re.search(r'<w:rPr>.*?</w:rPr>', p, re.S)
    rpr = rpr.group(0) if rpr else ''
    head = re.match(r'<w:p(?: [^>]*)?>', p).group(0)
    ppr = re.search(r'<w:pPr>.*?</w:pPr>', p, re.S)
    return head + (ppr.group(0) if ppr else '') + f'<w:r>{rpr}<w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>'

def empty_para(p):
    head = re.match(r'<w:p(?: [^>]*)?>', p); ppr = re.search(r'<w:pPr>.*?</w:pPr>', p, re.S)
    return (head.group(0) if head else '<w:p>') + (ppr.group(0) if ppr else '') + '</w:p>'

def convert_block(block, lang):
    """block: a cell or the body outside tables. Keep/strip paragraphs by language."""
    paras = list(P_RE.finditer(block))
    if not paras: return block
    keep = []
    pending_no = ''   # "1." carried from a dropped English paragraph to its Chinese twin
    for m in paras:
        p = m.group(0); t = ptext(p).strip()
        if not t: keep.append(p); continue
        kind = classify(t)
        if lang == "en":
            if kind == "zh": continue
            keep.append(set_ptext(p, to_en(t)) if kind == "mixed" else p)
        else:
            if kind == "en":
                n = re.match(r'(\d+\.)\s', t); pending_no = (n.group(1) + '  ') if n else ''
                continue
            zt = to_zh(t) if (kind == "mixed" or LATIN_WORD.search(t)) else re.sub(r'^[\u3000\s]+', '', t)
            if pending_no and not re.match(r'\d+\.', zt): zt = pending_no + zt
            pending_no = ''
            keep.append(set_ptext(p, zt))
    if not keep: keep = [empty_para(paras[0].group(0))]
    out, pos = [], 0
    first = True
    for m in paras:
        out.append(block[pos:m.start()]); pos = m.end()
        if first: out.append(''.join(keep)); first = False
    out.append(block[pos:])
    return ''.join(out)

def convert_doc(xml, lang):
    body = re.search(r'<w:body>(.*)</w:body>', xml, re.S)
    inner = body.group(1)
    out, pos = [], 0
    for m in re.finditer(r'<w:tbl>.*?</w:tbl>', inner, re.S):
        out.append(convert_block(inner[pos:m.start()], lang))
        tbl = m.group(0)
        tbl = TC_RE.sub(lambda c: convert_block(c.group(0), lang), tbl)
        out.append(tbl); pos = m.end()
    out.append(convert_block(inner[pos:], lang))
    return xml[:body.start(1)] + ''.join(out) + xml[body.end(1):]

def label_map(xml, mapping):
    for tc in TC_RE.findall(xml):
        ps = [ptext(p).strip() for p in P_RE.findall(tc)]
        ps = [p for p in ps if p]
        if len(ps) >= 2 and has_latin(ps[0]) and not has_cjk(ps[0]) and has_cjk(ps[1]) and not has_latin(ps[1]):
            mapping[ps[1]] = ps[0]

def write_variant(src, suffix, xml, outdir):
    zin = zipfile.ZipFile(src); out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, xml.encode("utf-8") if item.filename == "word/document.xml" else zin.read(item.filename))
    dst = ROOT / outdir / (src.stem + f" ({suffix}).docx")
    if not DRY: dst.write_bytes(out.getvalue())
    return dst

def main():
    mapping = {}
    for rel, outdir in SOURCES:
        src = ROOT / rel
        if not src.exists(): print(f"skip (missing): {rel}"); continue
        xml = zipfile.ZipFile(src).read("word/document.xml").decode("utf-8")
        label_map(xml, mapping)
        en = write_variant(src, "EN", convert_doc(xml, "en"), outdir)
        zh = write_variant(src, "ZH", convert_doc(xml, "zh"), outdir)
        print(f"{rel} -> {en.name} | {zh.name}")
    mp = ROOT / "tools" / "cif_labels_zh.json"
    if not DRY: mp.write_text(json.dumps(mapping, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"label map: {len(mapping)} entries -> {mp.relative_to(ROOT)}")

if __name__ == "__main__":
    main()
