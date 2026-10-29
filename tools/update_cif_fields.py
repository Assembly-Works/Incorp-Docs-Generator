#!/usr/bin/env python3
"""Add the fields the AW CRM and the incorporation pack need to the Client Information Forms.

Rows are cloned from an existing label/value row of the same table (so fonts, shading, borders
and the bilingual label layout are kept) and inserted after an anchor row found by its English
label. Idempotent: a row whose English label already exists is not inserted twice.

Targets: the bilingual masters under `Client Documents by Stage/1 - Onboarding and KYC (before anything else)/_bilingual masters/`;
re-run tools/split_cif_languages.py afterwards to regenerate the EN / ZH forms. Usage: python3 tools/update_cif_fields.py [--dry-run]
"""
import io, re, sys, zipfile, html
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
DRY = "--dry-run" in sys.argv

TR_RE = re.compile(r'<w:tr[ >].*?</w:tr>', re.S)
TC_RE = re.compile(r'<w:tc>.*?</w:tc>', re.S)
T_RE = re.compile(r'<w:t(?: [^>]*)?>(.*?)</w:t>', re.S)

def cell_text(tc): return html.unescape(''.join(T_RE.findall(tc))).strip()

def set_cell(tc, en, zh=None, value_style_from=None):
    """Label cell: first <w:t> gets `en`, last <w:t> gets `zh` (others emptied)."""
    ts = list(T_RE.finditer(tc))
    if not ts: return tc
    out, pos = [], 0
    for i, m in enumerate(ts):
        out.append(tc[pos:m.start()])
        txt = en if i == 0 else (zh if (i == len(ts) - 1 and zh is not None) else "")
        out.append(f'<w:t xml:space="preserve">{escape(txt)}</w:t>')
        pos = m.end()
    out.append(tc[pos:])
    return ''.join(out)

def value_cell(tc, text):
    """Value cell: strip existing runs; add one run with `text` (may be empty)."""
    runs = re.findall(r'<w:r>.*?</w:r>', tc, re.S)
    rpr = ''
    if runs:
        m = re.search(r'<w:rPr>.*?</w:rPr>', runs[0], re.S); rpr = m.group(0) if m else ''
    tc = re.sub(r'<w:r>.*?</w:r>', '', tc, flags=re.S)
    # an empty cell may hold a self-closing paragraph (<w:p/>): open it so a run can go in
    tc = re.sub(r'<w:p(\s[^>]*)?\s*/>', lambda m: f'<w:p{m.group(1) or ""}></w:p>', tc)
    if text:
        tc = tc.replace('</w:p></w:tc>', f'<w:r>{rpr}<w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p></w:tc>', 1)
    return tc

def make_row(template_row, en, zh, value):
    tcs = list(TC_RE.finditer(template_row))
    if len(tcs) < 2: return None
    a, b = tcs[0], tcs[1]
    # value run style: borrow a run from the label cell if the value cell has none
    vcell = value_cell(b.group(0), value)
    if value and '<w:r>' not in vcell:
        m = re.search(r'<w:rPr>.*?</w:rPr>', a.group(0), re.S); rpr = m.group(0) if m else ''
        vcell = b.group(0)
        vcell = re.sub(r'<w:r>.*?</w:r>', '', vcell, flags=re.S)
        vcell = re.sub(r'<w:p(\s[^>]*)?\s*/>', lambda m: f'<w:p{m.group(1) or ""}></w:p>', vcell)
        vcell = vcell.replace('</w:p></w:tc>', f'<w:r>{rpr}<w:t xml:space="preserve">{escape(value)}</w:t></w:r></w:p></w:tc>', 1)
    return template_row[:a.start()] + set_cell(a.group(0), en, zh) + template_row[a.end():b.start()] + vcell + template_row[b.end():]

def insert_after(xml, anchor_en, rows, value_template_en=None):
    """rows: list of (en, zh, value). Clone the anchor row (or the row labelled value_template_en)."""
    trs = list(TR_RE.finditer(xml))
    def find(label):
        for m in trs:
            tcs = TC_RE.findall(m.group(0))
            if tcs and cell_text(tcs[0]).startswith(label): return m
        return None
    anchor = find(anchor_en)
    if not anchor: return xml, 0
    tmpl = find(value_template_en) if value_template_en else anchor
    tmpl = tmpl or anchor
    existing = {cell_text(TC_RE.findall(m.group(0))[0])[:40] for m in trs if TC_RE.findall(m.group(0))}
    new = ''
    n = 0
    for en, zh, value in rows:
        if any(e.startswith(en[:40]) for e in existing): continue
        r = make_row(tmpl.group(0), en, zh, value)
        if r: new += r; n += 1
    return xml[:anchor.end()] + new + xml[anchor.end():], n

def replace_value(xml, label_en, new_value):
    for m in TR_RE.finditer(xml):
        tcs = list(TC_RE.finditer(m.group(0)))
        if len(tcs) >= 2 and cell_text(tcs[0].group(0)).startswith(label_en):
            if cell_text(tcs[1].group(0)) == new_value: return xml, 0
            row = m.group(0)
            row = row[:tcs[1].start()] + value_cell(tcs[1].group(0), new_value) + row[tcs[1].end():]
            return xml[:m.start()] + row + xml[m.end():], 1
    return xml, 0

NO_YES = "☐ No 否      ☐ Yes 是 — details below 详情如下"

def update_individual(xml):
    n = 0
    xml, k = insert_after(xml, "Full Legal Name", [
        ("Given Name(s)", "名", ""),
        ("Family Name / Surname", "姓氏", ""),
    ], "Country of Birth"); n += k
    xml, k = replace_value(xml, "Singapore Residency Status",
        "☐ Citizen 公民   ☐ PR 永久居民   ☐ EP 就业准证   ☐ SP   ☐ WP   ☐ DP 家属准证   ☐ LTVP 长期探访准证   ☐ Foreigner (no Singapore pass) 外国人"); n += k
    xml, k = insert_after(xml, "Phone Number (mobile)", [
        ("Acting as a nominee director or nominee shareholder for another person? *", "是否作为提名董事／提名股东为他人代持？", NO_YES),
        ("Nominator — full name, ID / UEN, nationality or jurisdiction, address", "提名人 — 全名、证件号／UEN、国籍或注册地、地址", ""),
        ("If to be appointed a director: are you an Employment Pass holder, and has MOM consent been obtained?", "如将出任董事：是否持有就业准证？是否已获人力部同意？", "☐ Not applicable 不适用      ☐ EP holder — MOM consent obtained 已获同意      ☐ EP holder — consent pending 待批"),
    ], "Country of Birth"); n += k
    return xml, n

def update_new_incorp(xml):
    n = 0
    xml, k = insert_after(xml, "Registered Office Address in Singapore", [
        ("Company Contact Email *", "公司联系电子邮件", ""),
        ("Company Contact Phone *", "公司联系电话", ""),
        ("Primary Contact Person (name & role)", "主要联系人（姓名及职务）", ""),
        ("Constitution", "公司章程", "☐ Adopt the model constitution 采用标准章程      ☐ Own constitution (attach) 自备章程（请附上）"),
    ], "Proposed Company Name – 2nd choice"); n += k
    xml, k = insert_after(xml, "Company Secretary", [
        ("Proposed Directors — one per line: full name | NRIC / passport no. | nationality | Singapore resident? *", "拟任董事 — 每行一人：全名｜证件号｜国籍｜是否新加坡居民", ""),
        ("Managing Director / CEO (if any)", "董事总经理／首席执行官（如有）", ""),
        ("If Assembly Works provides a nominee director: authorised person who will instruct the nominee (name, NRIC / passport, address)", "如由 Assembly Works 提供提名董事：授权指示人（姓名、证件号、地址）", ""),
        ("Shares per class and amount paid per shareholder, if not all ordinary shares paid pro-rata", "各类别股份及各股东实缴金额（如非全部普通股或非按比例）", ""),
    ], "Proposed Company Name – 2nd choice"); n += k
    xml, k = insert_after(xml, "Name & Country of Ultimate Holding Company", [
        ("Any person (other than a shareholder of 25% or more) who holds 25% or more of the voting rights, may appoint or remove a majority of the directors, or has significant influence or control over the company? *", "除持股≥25%的股东外，是否有人持有≥25%表决权、可任免过半数董事、或对公司有重大影响或控制？", "☐ No 否      ☐ Yes 是 — name(s) and basis 姓名及依据: ______________________"),
    ], "Name & Country of Ultimate Holding Company"); n += k
    return xml, n

def update_existing(xml):
    n = 0
    anchor = "Website (if any)" if "Website (if any)" in xml else "Phone Number"
    xml, k = insert_after(xml, anchor, [
        ("Current Directors — one per line: full name | NRIC / passport no. | nationality | date of appointment", "现任董事 — 每行一人：全名｜证件号｜国籍｜委任日期", ""),
        ("Company Secretary (name)", "公司秘书（姓名）", ""),
        ("Financial Year End", "财政年度截止日", ""),
    ], anchor); n += k
    xml, k = insert_after(xml, "Name & Country of Ultimate Holding Company", [
        ("Any person (other than a shareholder of 25% or more) who holds 25% or more of the voting rights, may appoint or remove a majority of the directors, or has significant influence or control over the company? *", "除持股≥25%的股东外，是否有人持有≥25%表决权、可任免过半数董事、或对公司有重大影响或控制？", "☐ No 否      ☐ Yes 是 — name(s) and basis 姓名及依据: ______________________"),
    ], "Name & Country of Ultimate Holding Company"); n += k
    return xml, n

CF = "Client Documents by Stage/1 - Onboarding and KYC (before anything else)/_bilingual masters"
TARGETS = [
    (f"{CF}/CIF - Individual.docx", update_individual),
    (f"{CF}/Full (Artemis)/CIF - Individual.docx", update_individual),
    (f"{CF}/Full (Artemis)/CIF - Local Company (New Incorporation).docx", update_new_incorp),
    (f"{CF}/CIF - Local Company (Existing Company).docx", update_existing),
    (f"{CF}/Full (Artemis)/CIF - Local Company (Existing Company).docx", update_existing),
]

def main():
    for rel, fn in TARGETS:
        p = ROOT / rel
        if not p.exists(): print(f"skip (missing): {rel}"); continue
        zin = zipfile.ZipFile(io.BytesIO(p.read_bytes()))
        xml = zin.read("word/document.xml").decode("utf-8")
        xml, n = fn(xml)
        print(f"{rel}: {n} rows added")
        if DRY or not n: continue
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, xml.encode("utf-8") if item.filename == "word/document.xml" else zin.read(item.filename))
        p.write_bytes(out.getvalue())

if __name__ == "__main__":
    main()
