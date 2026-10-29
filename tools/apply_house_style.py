#!/usr/bin/env python3
"""House style for every Word template: Times New Roman throughout, body text justified.

Joey's rule (29 Oct 2026): all documents in Times New Roman, alignment justified.

- Fonts: every w:rFonts gets ascii / hAnsi / cs = Times New Roman (eastAsia is left alone so
  Chinese text keeps its CJK font); theme-font attributes are dropped; styles.xml docDefaults and
  the Normal style get an explicit Times New Roman. Headers and footers included.
- Justify: body paragraphs (outside tables) with no alignment or left alignment become
  justified; centred / right paragraphs are left as they are. Table cells are not touched.

Idempotent. Usage: python3 tools/apply_house_style.py [--dry-run] [files...]
"""
import io, re, sys, zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DRY = "--dry-run" in sys.argv
FONT = "Times New Roman"

DEFAULT_TARGETS = [
    "Client Documents by Stage/AW Master Incorp Template Pack.docx", "Templates/AW Master Incorp Template Pack.docx",
    "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/A - Engagement Letter.docx", "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/B - Form 45 - Consent to act as Director.docx",
    "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/C - Form 45B - Consent to act as Secretary.docx", "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/D - Nominee Director Agreement.docx",
    "Client Documents by Stage/3 - Post-incorporation (once ACRA issues the UEN)/E - First Directors' Resolution.docx", "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/F - RORC Notice.docx",
    "Client Documents by Stage/3 - Post-incorporation (once ACRA issues the UEN)/G - Director's Resolution.docx", "Client Documents by Stage/3 - Post-incorporation (once ACRA issues the UEN)/H - Member's Resolution.docx",
    "Client Documents by Stage/Sole proprietorship/SP-A - Engagement Letter.docx", "Client Documents by Stage/Sole proprietorship/SP-B - Sole Proprietorship Information Form.docx",
]

def fix_fonts(xml):
    def repl(m):
        tag = m.group(0)
        tag = re.sub(r'\sw:(ascii|hAnsi|cs|asciiTheme|hAnsiTheme|cstheme|eastAsiaTheme)="[^"]*"', '', tag)
        return tag[:-2] + f' w:ascii="{FONT}" w:hAnsi="{FONT}" w:cs="{FONT}"/>'
    return re.sub(r'<w:rFonts\b[^>]*/>', repl, xml)

def fix_styles(xml):
    xml = fix_fonts(xml)
    if '<w:rFonts' not in xml.split('</w:docDefaults>')[0] and '<w:docDefaults>' in xml:
        xml = xml.replace('<w:rPrDefault><w:rPr>', f'<w:rPrDefault><w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" w:cs="{FONT}"/>', 1)
    return xml

def justify_body(xml):
    """Paragraphs outside tables: add <w:jc w:val="both"/> where there is none or it is left."""
    body = re.search(r'<w:body>(.*)</w:body>', xml, re.S)
    if not body: return xml
    inner = body.group(1)
    out, pos = [], 0
    for m in re.finditer(r'<w:tbl>.*?</w:tbl>|<w:p[ >].*?</w:p>|<w:p/>', inner, re.S):
        out.append(inner[pos:m.start()]); el = m.group(0); pos = m.end()
        if el.startswith('<w:tbl>') or el == '<w:p/>': out.append(el); continue
        if '<w:jc ' in el:
            el = re.sub(r'<w:jc w:val="(left|start)"/>', '<w:jc w:val="both"/>', el)
        elif '<w:pPr>' in el:
            el = el.replace('<w:pPr>', '<w:pPr><w:jc w:val="both"/>', 1)
        elif re.match(r'<w:p[ >]', el) and '<w:pPr' not in el:
            el = re.sub(r'^(<w:p(?: [^>]*)?>)', r'\1<w:pPr><w:jc w:val="both"/></w:pPr>', el, count=1)
        out.append(el)
    out.append(inner[pos:])
    return xml[:body.start(1)] + ''.join(out) + xml[body.end(1):]

def restyle(data):
    zin = zipfile.ZipFile(io.BytesIO(data)); out = io.BytesIO(); changed = False
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "word/document.xml":
                xml = raw.decode("utf-8"); new = justify_body(fix_fonts(xml))
            elif re.match(r'word/(header|footer|footnotes|endnotes|comments)\d*\.xml$', item.filename):
                xml = raw.decode("utf-8"); new = fix_fonts(xml)
            elif item.filename == "word/styles.xml":
                xml = raw.decode("utf-8"); new = fix_styles(xml)
            else:
                zout.writestr(item, raw); continue
            changed |= (new != xml)
            zout.writestr(item, new.encode("utf-8"))
    return out.getvalue(), changed

def main():
    files = [a for a in sys.argv[1:] if not a.startswith("-")] or DEFAULT_TARGETS
    for rel in files:
        p = (ROOT / rel) if not Path(rel).is_absolute() else Path(rel)
        if not p.exists(): print(f"skip (missing): {rel}"); continue
        new, changed = restyle(p.read_bytes())
        print(f"{rel}: {'restyled' if changed else 'already in house style'}")
        if changed and not DRY: p.write_bytes(new)

if __name__ == "__main__":
    main()
