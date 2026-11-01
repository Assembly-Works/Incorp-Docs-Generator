"""Corporate CIF: Joey's 1 Nov 2026 edit -> officers summarised, full KYC only for UBOs.
usage: python3 edit_corp_cif.py <joey.docx> <old_corp.docx (for tick options)> <out.docx> [--no-ticks]
"""
import sys, copy, re
from docx import Document
from docx.text.paragraph import Paragraph
from lxml import etree

SRC, OLD, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
TICKS = "--ticks" in sys.argv   # the nested option grids survived Joey's edit; only add text ticks on request
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
d = Document(SRC); od = Document(OLD)
body = d.element.body

def ptext(p): return ''.join(t.text or '' for t in p.iter(W + 't'))
def cell_text(tc): return '\n'.join(ptext(p).strip() for p in tc.findall(W + 'p') if ptext(p).strip())
def label_of(tc): return re.sub(r'\s+', ' ', cell_text(tc).split('\n')[0]).strip()

def set_para_text(p, text):
    """Keep the first run's formatting, replace the text, drop the other runs."""
    runs = p.findall(W + 'r')
    if not runs:
        r = etree.SubElement(p, W + 'r'); rpr = p.find(W + 'pPr/' + W + 'rPr')
        if rpr is not None: r.append(copy.deepcopy(rpr))
        runs = [r]
    for r in runs[1:]: p.remove(r)
    r = runs[0]
    for t in r.findall(W + 't'): r.remove(t)
    for br in r.findall(W + 'lastRenderedPageBreak'): r.remove(br)
    t = etree.SubElement(r, W + 't'); t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

def set_cell(tc, lines):
    """First line keeps the label formatting; further lines are copies of the first paragraph (not bold)."""
    ps = tc.findall(W + 'p')
    for p in ps[1:]: tc.remove(p)
    set_para_text(ps[0], lines[0])
    for ln in lines[1:]:
        p = copy.deepcopy(ps[0]); set_para_text(p, ln)
        for b in p.iter(W + 'b'): b.getparent().remove(b)
        for b in p.iter(W + 'bCs'): b.getparent().remove(b)
        tc.append(p)

def tables(): return [k for k in body.iterchildren() if k.tag.endswith('}tbl')]
def paras(): return [k for k in body.iterchildren() if k.tag.endswith('}p')]
def find_para(prefix):
    for p in paras():
        if ptext(p).strip().startswith(prefix): return p
    raise KeyError(prefix)
def rows_by_label(tbl):
    out = {}
    for tr in tbl.findall(W + 'tr'):
        tcs = tr.findall(W + 'tc')
        if tcs: out.setdefault(label_of(tcs[0]), []).append(tr)
    return out

# ---------- tick options: Joey's edit dropped the nested option tables; put plain-text ticks back ----------
YN = ["\u2610  No        \u2610  Yes \u2014 provide details below"]
OPTIONS = {
  "Ownership Structure Layers": ["\u2610  1 \u2014 the shareholders are the UBOs",
                                 "\u2610  2 \u2014 one corporate shareholder before the UBOs",
                                 "\u2610  3 or more \u2014 several corporate layers before the UBOs"],
  "Is the Ultimate Holding Company a Regulated Entity": ["\u2610  Yes        \u2610  No        \u2610  Not applicable (no holding company)"],
  "FATCA Classification of the Entity": ["\u2610  US Person (US incorporated / US TIN holder)",
                                         "\u2610  Foreign Financial Institution (FFI) \u2014 provide GIIN",
                                         "\u2610  Active Non-Financial Foreign Entity (Active NFFE)",
                                         "\u2610  Passive Non-Financial Foreign Entity (Passive NFFE)",
                                         "\u2610  Exempt Beneficial Owner",
                                         "\u2610  Other (specify): ______________________"],
  "CRS Classification of the Entity": ["\u2610  Financial Institution",
                                       "\u2610  Active NFE",
                                       "\u2610  Passive NFE \u2014 controlling persons must be identified in Section 6",
                                       "\u2610  Other (specify): ______________________"],
  "Is the entity, its UBO, or any CRP subject to any sanctions": YN,
  "Is this CRP a US Person under FATCA?": ["\u2610  No        \u2610  Yes \u2014 provide US TIN above"],
  "Is this CRP a PEP or family member": YN,
  "Is this CRP an undischarged bankrupt?": YN,
}
def restore_ticks(tr, label_key):
    if not TICKS: return
    opts = [v for k, v in OPTIONS.items() if label_key.startswith(k)]
    if not opts: return
    tcs = tr.findall(W + 'tc')
    for i in range(0, len(tcs) - 1, 2):
        if label_of(tcs[i]) == label_key:
            dst = tcs[i + 1]
            ps = dst.findall(W + 'p')
            for p in ps[1:]: dst.remove(p)
            set_para_text(ps[0], opts[0][0])
            for ln in opts[0][1:]:
                q = copy.deepcopy(ps[0]); set_para_text(q, ln); dst.append(q)
            for p in dst.findall(W + 'p'):
                for b in list(p.iter(W + 'b')) + list(p.iter(W + 'bCs')): b.getparent().remove(b)
            return

tb = tables()
sec1, sec2, sec3, sec4, crp, sign = tb[0], tb[1], tb[2], tb[3], tb[4], tb[5]

# ---------- Section 1: add B. BUSINESS (mirrors Joey's individual form, section 2) ----------
r1 = sec1.findall(W + 'tr')
hdr_tpl, row_tpl = r1[0], r1[1]
def mk_hdr(text):
    tr = copy.deepcopy(hdr_tpl); set_cell(tr.findall(W + 'tc')[0], [text]); return tr
def mk_row(label_lines):
    tr = copy.deepcopy(row_tpl); tcs = tr.findall(W + 'tc')
    set_cell(tcs[0], label_lines)
    for p in tcs[1].findall(W + 'p')[1:]: tcs[1].remove(p)
    for r in tcs[1].findall(W + 'p')[0].findall(W + 'r'): tcs[1].findall(W + 'p')[0].remove(r)
    return tr
sec1.append(mk_hdr("B. BUSINESS"))
sec1.append(mk_row(["Principal business activity *", "Nature of the products / services; SSIC code if known"]))
sec1.append(mk_row(["Primary countries of business dealings *"]))
sec1.append(mk_row(["Does the entity deal with any individual or entity from the following countries:",
                    "- Democratic People's Republic of Korea", "- Democratic Republic of the Congo", "- Iran",
                    "- Libya", "- Somalia", "- South Sudan", "- Sudan", "- Yemen",
                    "If “Yes”, please indicate the specific countries and the nature of those dealings."]))

# ---------- Section 2 / 4: put the tick options back ----------
for tr in sec2.findall(W + 'tr'):
    restore_ticks(tr, label_of(tr.findall(W + 'tc')[0]))
for tr in sec4.findall(W + 'tr'):
    restore_ticks(tr, label_of(tr.findall(W + 'tc')[0]))

# ---------- headings ----------
set_para_text(find_para("SECTION 6"), "SECTION 4  TAX RESIDENCY & FATCA / CRS CLASSIFICATION")
h7 = find_para("SECTION 7"); set_para_text(h7, "SECTION 6  ULTIMATE BENEFICIAL OWNERS (UBOs)")
intro7 = find_para("Complete one block per director")
set_para_text(intro7,
    "Complete one block for each individual who ultimately owns or controls the entity: anyone holding 25% or more "
    "of the shares or voting rights, directly or through other entities, or who otherwise controls it (for example "
    "the right to appoint or remove a majority of the directors). If no individual qualifies, complete a block for "
    "the senior managing official. Duplicate the block on additional pages if there are more than three UBOs.")
set_para_text(find_para("SECTION 12"), "SECTION 7  CLIENT DECLARATION")
for p in paras():
    t = ptext(p)
    if "all CRPs disclosed in Section 7" in t:
        set_para_text(p, t.replace("all CRPs disclosed in Section 7", "all persons disclosed in Sections 5 and 6"))

# ---------- Section 5: officers, names and identifying particulars only ----------
h5 = copy.deepcopy(h7); set_para_text(h5, "SECTION 5  DIRECTORS, SIGNATORIES & SENIOR MANAGEMENT")
i5 = copy.deepcopy(intro7); set_para_text(i5,
    "List every director, nominee director, authorised signatory and member of senior management. Names and "
    "identifying particulars only: these persons are screened, but full KYC particulars are collected only for the "
    "ultimate beneficial owners in Section 6. Assembly Works may ask for further particulars of any officer after "
    "screening. Attach a list if there are more than four.")
t5 = copy.deepcopy(sec1)
for tr in t5.findall(W + 'tr'): t5.remove(tr)
for n in range(1, 5):
    t5.append(mk_hdr(f"OFFICER {n}"))
    t5.append(mk_row(["Full legal name"]))
    t5.append(mk_row(["Role", "Director / Nominee director / Authorised signatory / Senior management"]))
    t5.append(mk_row(["Nationality"]))
    t5.append(mk_row(["Date of birth"]))
    t5.append(mk_row(["Identification type and number"]))
    t5.append(mk_row(["Country of residence"]))
h7.addprevious(h5); h7.addprevious(i5); h7.addprevious(t5)
spacer = copy.deepcopy(paras()[-1])  # an empty-ish paragraph for breathing room
for r in spacer.findall(W + 'r'): spacer.remove(r)
h7.addprevious(spacer)

# ---------- the UBO blocks (the old CRP blocks) ----------
UBO_ROLE = ["☐  Holds 25% or more of the shares / voting rights directly",
            "☐  Holds 25% or more through one or more other entities",
            "☐  Controls the entity by other means (e.g. appoints or removes a majority of the directors)",
            "☐  Senior managing official (no individual holds 25% or more)",
            "Also:   ☐  Director     ☐  Authorised signatory"]
for tr in list(crp.findall(W + 'tr')):
    tcs = tr.findall(W + 'tc')
    lab = label_of(tcs[0])
    m = re.match(r'^CRP (\d)$', lab)
    if m: set_cell(tcs[0], [f"UBO {m.group(1)}"]); continue
    if lab in ("Status", "Date Appointed"): crp.remove(tr); continue
    if lab == "Role / Position":
        set_cell(tcs[0], ["How this person is a UBO"])
        for nested in tcs[1].findall(W + 'tbl'): tcs[1].remove(nested)
        set_cell(tcs[1], UBO_ROLE)
        for p in tcs[1].findall(W + 'p'):
            for b in list(p.iter(W + 'b')) + list(p.iter(W + 'bCs')): b.getparent().remove(b)
        continue
    for i in range(0, len(tcs) - 1, 2):
        l = label_of(tcs[i])
        restore_ticks(tr, l)
        if "CRP" in l:
            set_cell(tcs[i], [l.replace("this CRP", "this person").replace("CRP", "person")])

# ---------- declaration bullet about officers ----------
d.save(OUT)
print("written", OUT)
