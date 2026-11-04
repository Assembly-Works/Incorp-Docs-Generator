#!/usr/bin/env python3
"""Fill a CIF .docx for testing: fill_cif.py src.docx dst.docx spec.json
spec = {"rows": {"<label prefix>": "value" | {"tick": "option text"}}, "table": {"header": "Name", "rows": [[...]]}}"""
import json, re, sys, zipfile, html
src, dst, spec = sys.argv[1], sys.argv[2], json.load(open(sys.argv[3], encoding="utf-8"))
z = zipfile.ZipFile(src); xml = z.read("word/document.xml").decode("utf-8")
T_RE = re.compile(r'<w:t(?: [^>]*)?>(.*?)</w:t>', re.S)
P_RE = re.compile(r'<w:p(?: [^>]*)?/>|<w:p[ >].*?</w:p>', re.S)
CJK = re.compile(r'[　-〿㐀-䶿一-鿿＀-￯]')
def ptexts(frag): return [html.unescape(''.join(T_RE.findall(p))) for p in P_RE.findall(frag)]
def label(cell):
    ps=[t.strip() for t in ptexts(cell) if t.strip()]
    if not ps: return ""
    lab=CJK.sub('',ps[0]).replace('*','').strip()
    return re.sub(r'\s+',' ',lab) if re.search(r'[A-Za-z]{3,}',lab) else ps[0].replace('*','').strip()
def set_cell(cell, value):
    # put value into the first paragraph of the cell
    m = re.search(r'<w:p(?: [^>]*)?/>|<w:p[ >].*?</w:p>', cell, re.S)
    p = m.group(0)
    if p.endswith('/>') and p != '<w:p/>': p = '<w:p/>'
    run = ''.join(f'<w:r><w:t xml:space="preserve">{html.escape(line)}</w:t></w:r>' + ('<w:r><w:br/></w:r>' if i < len(value.split("\n"))-1 else '') for i, line in enumerate(value.split("\n")))
    if p == '<w:p/>': newp = f'<w:p>{run}</w:p>'
    elif '</w:pPr>' in p: newp = p.replace('</w:pPr>', '</w:pPr>' + run, 1)
    else: newp = p.replace('<w:p>', '<w:p>' + run, 1) if p.startswith('<w:p>') else re.sub(r'(<w:p[^>]*>)', r'\1' + run.replace('\\', '\\\\'), p, 1)
    return cell[:m.start()] + newp + cell[m.end():]
def tick(cell, option):
    # the ☐ immediately preceding the option text becomes ☒ (text may be split across runs: operate on joined text per paragraph)
    txt = ''.join(ptexts(cell))
    idx = txt.find(option)
    if idx < 0: raise SystemExit("option not found: " + option + " in " + txt)
    box = txt.rfind('☐', 0, idx)
    # count which ☐ it is overall
    n = txt[:box].count('☐')
    out, seen = [], 0
    pos = 0
    def repl(m):
        nonlocal seen
        s = m.group(0)
        res = ''
        for ch in s:
            if ch == '☐':
                res += '☒' if seen == n else ch; seen += 1
            else: res += ch
        return res
    return re.sub(r'<w:t(?: [^>]*)?>.*?</w:t>', lambda m: repl(m), cell, flags=re.S)

rows = dict(spec.get("rows", {}))
done = set()
def process_tbl(tbl):
    out = []
    for tr in re.findall(r'<w:tr[ >].*?</w:tr>', tbl, re.S):
        cells = re.findall(r'<w:tc>.*?</w:tc>', tr, re.S)
        new_tr = tr
        if len(cells) in (2, 4) or (len(cells) == 3):
            pairs = [(0, 1), (2, 3)] if len(cells) == 4 else [(0, 1)]
            for li, vi in pairs:
                if vi >= len(cells): continue
                lab = label(cells[li])
                for key in list(rows):
                    if key in done: continue
                    if lab.lower().startswith(key.lower()):
                        v = rows[key]
                        if isinstance(v, dict) and "tick" in v:
                            if len(cells) == 3:
                                joined = cells[1] + cells[2]
                                nc = [cells[0]] + [tick(c, v["tick"]) if v["tick"] in ''.join(ptexts(c)) else c for c in cells[1:]]
                                if v.get("text"):
                                    nc[2] = set_cell(nc[2], v["text"]) if v["tick"] in ''.join(ptexts(cells[2])) else nc[2]
                            else:
                                nc = list(cells); nc[vi] = tick(cells[vi], v["tick"])
                                if v.get("text"): nc[vi] = nc[vi].replace('</w:tc>', f'<w:p><w:r><w:t xml:space="preserve">{html.escape(v["text"])}</w:t></w:r></w:p></w:tc>')
                        else:
                            nc = list(cells); nc[vi] = set_cell(cells[vi], v)
                        # rebuild tr
                        for old, new in zip(cells, nc):
                            if old != new: new_tr = new_tr.replace(old, new, 1)
                        cells = nc
                        done.add(key)
        out.append((tr, new_tr))
    for old, new in out:
        if old != new: tbl = tbl.replace(old, new, 1)
    return tbl
tbls = re.findall(r'<w:tbl>.*?</w:tbl>', xml, re.S)
for t in tbls:
    nt = process_tbl(t)
    if nt != t: xml = xml.replace(t, nt, 1)
# shareholder table
if "table" in spec:
    hdr = spec["table"]["header"]
    for t in re.findall(r'<w:tbl>.*?</w:tbl>', xml, re.S):
        trs = re.findall(r'<w:tr[ >].*?</w:tr>', t, re.S)
        if not trs: continue
        if hdr in ''.join(ptexts(trs[0])):
            nt = t
            for row_vals, tr in zip(spec["table"]["rows"], trs[1:]):
                cells = re.findall(r'<w:tc>.*?</w:tc>', tr, re.S)
                ntr = tr
                for i, v in enumerate(row_vals):
                    if v and i+1 < len(cells):
                        nc = set_cell(cells[i+1], v); ntr = ntr.replace(cells[i+1], nc, 1); cells[i+1] = nc
                nt = nt.replace(tr, ntr, 1)
            xml = xml.replace(t, nt, 1); break
missing = [k for k in rows if k not in done]
if missing: print("NOT FOUND:", missing)
zo = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
for item in z.infolist():
    data = xml.encode("utf-8") if item.filename == "word/document.xml" else z.read(item.filename)
    zo.writestr(item, data)
zo.close(); print("wrote", dst)
