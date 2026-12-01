#!/usr/bin/env python3
"""Read a completed Client Information Form (.docx) and emit the AW CRM payload as JSON.

    python3 tools/cif_to_crm.py "<completed CIF>.docx"            # JSON to stdout
    python3 tools/cif_to_crm.py "<completed CIF>.docx" -o out.json

The form type is detected from its title. Output shape:

  form            individual | new_incorporation | existing_company | overseas_corporate
  raw             every label → value as read from the form (checkbox rows → ticked options)
  crm.person      arguments for crm_create_person   (individual form)
  crm.organisation arguments for crm_create_organisation (company forms)
  crm.addresses   arguments for crm_create_address  (kind, line1, postalCode, country)
  crm.contacts    arguments for crm_add_contact_channel / crm_create_customer_contact
  crm.relationships  director_of / shareholder_of / controller_of rows with attributes
  crm.console_only   identity numbers and dates of birth, stated plainly (Joey, 4 Nov 2026) —
                     the CRM's MCP tools still do not accept them, so they are keyed in the CRM
                     console by a person from this block
  kyc             screening inputs (PEP, sanctions, nominee, EP) — not CRM fields today;
                  carried as labels / notes until Kiaqi adds them

Nothing is sent anywhere: the JSON is reviewed, then Claude (or the aw-register API later)
makes the CRM calls.
"""
import json, re, sys, zipfile, html
from pathlib import Path

TR_RE = re.compile(r'<w:tr[ >].*?</w:tr>', re.S)
TC_RE = re.compile(r'<w:tc>.*?</w:tc>', re.S)
P_RE = re.compile(r'<w:p[ >].*?</w:p>', re.S)
T_RE = re.compile(r'<w:t(?: [^>]*)?>(.*?)</w:t>', re.S)
TICKED = "☒☑✓✔■"
CJK = re.compile(r'[　-〿㐀-䶿一-鿿＀-￯]')

def split_cells(tr):
    """Top-level <w:tc> blocks of a row, nested tables kept inside their cell."""
    out, depth, start = [], 0, None
    for m in re.finditer(r'<w:tc>|</w:tc>', tr):
        if m.group(0) == '<w:tc>':
            if depth == 0: start = m.start()
            depth += 1
        else:
            depth -= 1
            if depth == 0 and start is not None: out.append(tr[start:m.end()]); start = None
    return out
def split_rows(tbl):
    """Top-level <w:tr> blocks of a table."""
    out, depth, start = [], 0, None
    for m in re.finditer(r'<w:tr[ >]|</w:tr>', tbl):
        if m.group(0) != '</w:tr>':
            if depth == 0: start = m.start()
            depth += 1
        else:
            depth -= 1
            if depth == 0 and start is not None: out.append(tbl[start:m.end()]); start = None
    return out
def para_texts(xml_fragment):
    return [html.unescape(''.join(T_RE.findall(p.replace('<w:br/>', '<w:t>\n</w:t>')))) for p in P_RE.findall(xml_fragment)]

_ZH_MAP = None
def zh_map():
    global _ZH_MAP
    if _ZH_MAP is None:
        try: _ZH_MAP = json.loads((Path(__file__).resolve().parent / "cif_labels_zh.json").read_text(encoding="utf-8"))
        except Exception: _ZH_MAP = {}
    return _ZH_MAP

def english_label(cell):
    """First paragraph of the label cell, minus the Chinese and the Artemis asterisk.
    On a Chinese-only form the label is looked up in cif_labels_zh.json."""
    ps = [t.strip() for t in para_texts(cell) if t.strip()]
    if not ps: return ""
    lab = CJK.sub('', ps[0]).replace('*', '').strip()
    if not re.search(r'[A-Za-z]{3,}', lab):
        zh = re.sub(r'\s+', '', ps[0].replace('*', ''))
        for k, v in zh_map().items():
            if re.sub(r'\s+', '', k.replace('*', '')) == zh: return v
        return ps[0]
    return re.sub(r'\s+', ' ', lab)

def strip_zh(s):
    return re.sub(r'\s+', ' ', CJK.sub('', s)).strip()

def parse_checkbox(value):
    """'☐ No 否   ☒ Yes 是 — details' → ['Yes — details']; untouched boxes → []."""
    parts = re.split(r'[☐' + TICKED + r']', value)
    marks = re.findall(r'[☐' + TICKED + r']', value)
    picked = []
    for i, m in enumerate(marks):
        if m in TICKED and i + 1 < len(parts):
            raw = parts[i + 1]
            en = strip_zh(raw).strip(' —:-')
            if not en:   # Chinese-only form: translate the common answers
                zh = raw.strip(' —:-')
                head = zh.split()[0] if zh.split() else zh
                en = {"否": "No", "是": "Yes", "不适用": "Not applicable", "护照": "Passport", "身份证": "NRIC",
                      "其他": "Other", "公民": "Citizen", "永久居民": "PR", "男": "Male", "女": "Female",
                      "先生": "Mr", "女士": "Ms", "夫人": "Mdm", "博士": "Dr", "采用标准章程": "Adopt the model constitution",
                      "自备章程（请附上）": "Own constitution (attach)", "面对面": "Face-to-face", "非面对面": "Non face-to-face",
                      "由": "To be provided by Assembly Works"}.get(head, zh)
            picked.append(en)
    return [p for p in picked if p]

def read_form(path):
    """Rows come as label|value, label|value|label|value, or question|☐ No|☐ Yes; a value cell may
    hold its tick boxes in a nested one-row table (the 1 Nov 2026 Individual / Corporate forms), and a
    one-row ☐ No | ☐ Yes table may follow its question as a plain paragraph. Same rules as the
    in-browser reader in Incorporation Docs Generator.html (readCif)."""
    xml = zipfile.ZipFile(path).read('word/document.xml').decode('utf-8')
    body = xml.split('<w:body>', 1)[-1]
    title = ' '.join(t for t in para_texts(xml.split('<w:tbl>')[0]) if t.strip())
    rows, tables = {}, []
    def add(lab, v):
        v = v.strip()
        if lab and lab not in rows:
            rows[lab] = parse_checkbox(v) if ('☐' in v or any(ch in v for ch in TICKED)) else v
    def cell_text(c):
        # strip nested tables for the label; keep them (their text) for the value
        own = re.sub(r'<w:tbl>.*?</w:tbl>', '', c, flags=re.S)
        t = '\n'.join(x for x in para_texts(own) if x.strip())
        return t if t.strip() else '\n'.join(x for x in para_texts(c) if x.strip())
    # top-level tables with the paragraph that precedes each
    # walk the body: top-level tables (depth-counted, so a nested table stays inside its cell)
    # and the paragraphs between them
    items, depth, start, cursor = [], 0, None, 0
    for m in re.finditer(r'<w:tbl>|</w:tbl>', body):
        if m.group(0) == '<w:tbl>':
            if depth == 0:
                start = m.start()
                for pm in re.finditer(r'<w:p[ >].*?</w:p>|<w:p/>', body[cursor:start], re.S): items.append(('p', pm.group(0)))
            depth += 1
        else:
            depth -= 1
            if depth == 0 and start is not None:
                items.append(('tbl', body[start:m.end()])); cursor = m.end(); start = None
    last_para = ''
    for kind, frag in items:
        if kind == 'p':
            t = ''.join(T_RE.findall(frag)).strip()
            if t: last_para = html.unescape(t)
            continue
        tbl = frag
        grid, first = [], True
        for tr in split_rows(tbl):
            cells = split_cells(tr)
            texts = [cell_text(c) for c in cells]
            grid.append(texts)
            if first and last_para and len(cells) >= 2 and all(('☐' in t or any(ch in t for ch in TICKED)) for t in texts):
                add(english_label('<w:p>' + ''.join(f'<w:t>{html.escape(last_para)}</w:t>') + '</w:p>'), '   '.join(texts))
            elif len(cells) == 2: add(english_label(cells[0]), texts[1])
            elif len(cells) == 4: add(english_label(cells[0]), texts[1]); add(english_label(cells[2]), texts[3])
            elif len(cells) == 3 and ('☐' in texts[1] + texts[2] or any(ch in texts[1] + texts[2] for ch in TICKED)):
                add(english_label(cells[0]), texts[1] + '   ' + texts[2])
            first = False
        tables.append(grid)
        last_para = ''
    return title, rows, tables

def get(rows, prefix, default=""):
    for k, v in rows.items():
        if k.lower().startswith(prefix.lower()): return v
    return default

COUNTRY = {  # nationality / country words → ISO 3166-1 alpha-2 (extend as needed)
    "singapore": "SG", "singaporean": "SG", "malaysia": "MY", "malaysian": "MY", "china": "CN", "chinese": "CN",
    "prc": "CN", "hong kong": "HK", "taiwan": "TW", "taiwanese": "TW", "india": "IN", "indian": "IN",
    "indonesia": "ID", "indonesian": "ID", "japan": "JP", "japanese": "JP", "korea": "KR", "korean": "KR",
    "south korea": "KR", "thailand": "TH", "thai": "TH", "vietnam": "VN", "vietnamese": "VN", "philippines": "PH",
    "filipino": "PH", "australia": "AU", "australian": "AU", "new zealand": "NZ", "united kingdom": "GB",
    "british": "GB", "uk": "GB", "united states": "US", "american": "US", "usa": "US", "canada": "CA",
    "canadian": "CA", "germany": "DE", "german": "DE", "france": "FR", "french": "FR", "netherlands": "NL",
    "dutch": "NL", "switzerland": "CH", "swiss": "CH", "russia": "RU", "russian": "RU", "bvi": "VG",
    "british virgin islands": "VG", "cayman islands": "KY", "mauritius": "MU", "myanmar": "MM", "sri lanka": "LK",
    "bangladesh": "BD", "pakistan": "PK", "nepal": "NP", "uae": "AE", "united arab emirates": "AE", "italy": "IT",
    "italian": "IT", "spain": "ES", "spanish": "ES", "sweden": "SE", "swedish": "SE", "norway": "NO", "israel": "IL",
    "brazil": "BR", "brazilian": "BR", "south africa": "ZA", "nigeria": "NG", "nigerian": "NG", "cambodia": "KH",
    # Chinese-form spellings
    "新加坡": "SG", "中国": "CN", "中华人民共和国": "CN", "马来西亚": "MY", "香港": "HK", "台湾": "TW", "印度": "IN",
    "印度尼西亚": "ID", "印尼": "ID", "日本": "JP", "韩国": "KR", "泰国": "TH", "越南": "VN", "菲律宾": "PH",
    "澳大利亚": "AU", "澳洲": "AU", "新西兰": "NZ", "英国": "GB", "美国": "US", "加拿大": "CA", "德国": "DE",
    "法国": "FR", "荷兰": "NL", "瑞士": "CH", "俄罗斯": "RU", "英属维尔京群岛": "VG", "开曼群岛": "KY",
    "毛里求斯": "MU", "缅甸": "MM", "斯里兰卡": "LK", "孟加拉": "BD", "巴基斯坦": "PK", "阿联酋": "AE", "柬埔寨": "KH",
}
def iso2(s):
    s = (s or "").strip()
    if re.fullmatch(r'[A-Za-z]{2}', s): return s.upper()
    key = s.lower().strip(' .。')
    return COUNTRY.get(key, "") or COUNTRY.get(key.split(',')[0].split('(')[0].split('（')[0].strip(), "")

def iso_date(s):
    s = (s or "").strip()
    m = re.search(r'(\d{4})-(\d{2})-(\d{2})', s)
    if m: return m.group(0)
    m = re.search(r'(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})', s)
    if m: return f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    m = re.search(r'(\d{1,2})\s+([A-Za-z]{3})[a-z]*\.?,?\s+(\d{4})', s)
    if m:
        mon = "jan feb mar apr may jun jul aug sep oct nov dec".split().index(m.group(2).lower()[:3]) + 1
        return f"{m.group(3)}-{mon:02d}-{int(m.group(1)):02d}"
    m = re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日', s)
    if m: return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return ""

def split_address(addr):
    addr = ' '.join((addr or "").split())
    pc = re.search(r'(?:Singapore|S)\s*\(?(\d{6})\)?', addr, re.I)
    postal = pc.group(1) if pc else ""
    country = "SG" if (pc or re.search(r'singapore|新加坡', addr, re.I)) else ""
    out = {"line1": addr, "postalCode": postal or None, "country": country or None}
    if not country: out["note"] = "country not stated on the form — set before crm_create_address"
    return out

RESIDENCY = [("citizen", "citizen"), ("pr", "pr"), ("ep", "ep"), ("sp", "sp"), ("wp", "wp"), ("dp", "dp"), ("ltvp", "ltvp"), ("foreigner", "foreigner"), ("pass holder", "unknown")]

def individual(rows):
    full = get(rows, "Full Legal Name"); given = get(rows, "Given Name") or get(rows, "First Name"); family = get(rows, "Family Name") or get(rows, "Last Name")
    if full and not (given or family):
        parts = full.split(); family = parts[-1] if len(parts) > 1 else ""; given = ' '.join(parts[:-1]) or full
    res = get(rows, "Singapore Residency Status", [])
    residency = "unknown"
    for opt in (res if isinstance(res, list) else []):
        for key, code in RESIDENCY:
            if opt.lower().startswith(key): residency = code; break
    idtype = get(rows, "Identification Type", [])
    idtype = (idtype[0] if isinstance(idtype, list) and idtype else idtype if isinstance(idtype, str) else "").strip()
    idtype = ({"nric": "nric", "fin": "fin", "passport": "passport"}.get(idtype.lower().split()[0], "other") if idtype else None)
    nat = iso2(get(rows, "Nationality (primary)"))
    expiry = iso_date(get(rows, "Identity Expiry Date"))
    person = {k: v for k, v in {
        "fullNameOfficial": full or f"{given} {family}".strip(),
        "givenName": given or None, "familyName": family or None,
        "nationality": nat or None, "residencyStatus": residency,
        "idType": idtype,
        "idCountry": (iso2(get(rows, "Country of Issue")) or None) if idtype in ("other", None) else None,
        "idExpiry": expiry if idtype in ("nric", "fin", "other") and expiry else None,
        "passportCountry": (iso2(get(rows, "Country of Issue")) or nat or None) if idtype == "passport" else None,
        "passportExpiry": expiry if idtype == "passport" and expiry else None,
        "pepFlag": any(o.lower().startswith("yes") for o in (get(rows, "Are you a PEP", []) or get(rows, "Are you a Politically", []) or get(rows, "您是否为 PEP", []))),
        "email": get(rows, "Email Address") or None,
    }.items() if v not in (None, "", [])}
    nominee = get(rows, "Acting as a nominee", [])
    kyc = {
        "nominee": any(o.lower().startswith("yes") for o in nominee),
        "nominator": get(rows, "Nominator"),
        "ep_director": get(rows, "If to be appointed a director", []),
        "pep_details": get(rows, "PEP Details"), "sanctions": get(rows, "Are you subject to any sanctions", []),
        "bankrupt": get(rows, "Are you an undischarged bankrupt", []), "convicted": get(rows, "Convicted of any", []),
        "investigation": get(rows, "Under investigation", []), "details": get(rows, "Details of any"),
        "country_of_residence": get(rows, "Country of Residence"), "occupation": get(rows, "Occupation"),
        "industry": get(rows, "Industry"), "source_of_wealth": get(rows, "Source of Wealth"),
        "source_of_funds": get(rows, "Source of Funds"), "screening": get(rows, "Screening", ""),
    }
    return {
        "person": person,
        "console_only": {"idNumber": get(rows, "Identification Number"), "dateOfBirth": iso_date(get(rows, "Date of Birth")) or get(rows, "Date of Birth")},
        "addresses": [dict(kind="residential", **split_address(get(rows, "Residential Address")))] if get(rows, "Residential Address") else [],
        "contacts": [c for c in [
            {"kind": "email", "value": get(rows, "Email Address"), "label": "personal", "isPrimary": True} if get(rows, "Email Address") else None,
            {"kind": "phone", "value": get(rows, "Mobile Number") or get(rows, "Phone Number"), "label": "personal"} if (get(rows, "Mobile Number") or get(rows, "Phone Number")) else None] if c],
        "roles": get(rows, "This person is", []), "related_company": get(rows, "Related Company"),
    }, kyc

def table_rows(tables, header_starts):
    for grid in tables:
        for i, r in enumerate(grid):
            if r and len(r) >= 5 and (r[0].strip().startswith(header_starts) or re.search(r'name|姓名', r[1] or '', re.I) and re.search(r'shares|股份', r[4] or '', re.I)):
                return [row for row in grid[i + 1:] if len(row) >= 5 and any(c.strip() for c in row[1:])]
    return []

def company(rows, tables, new):
    name = get(rows, "Proposed Company Name – 1st") if new else (get(rows, "Company / Entity Name") or get(rows, "Company Name"))
    fye = get(rows, "Financial Year End")
    fye_txt = ' '.join(fye) if isinstance(fye, list) else fye
    fm = re.search(r'(\d{1,2})\s*([A-Za-z]{3})', fye_txt)
    fye_month = fye_day = None
    if fm:
        try:
            fye_month = "jan feb mar apr may jun jul aug sep oct nov dec".split().index(fm.group(2).lower()[:3]) + 1; fye_day = int(fm.group(1))
        except ValueError: pass
    org = {k: v for k, v in {
        "legalName": name, "entityType": "pte_ltd", "category": "company",
        "lifecycleStatus": "pending_incorporation" if new else "live",
        "relationshipStatus": "onboarding",
        "uen": None if new else (get(rows, "Incorporation / UEN") or None),
        "incorporationDate": None if new else (iso_date(get(rows, "Date of Incorporation")) or None),
        "fyeMonth": fye_month, "fyeDay": fye_day,
    }.items() if v not in (None, "")}
    ssic = get(rows, "Primary Business Activity"); ssic2 = get(rows, "Secondary Business Activity")
    reg = get(rows, "Registered Office Address")
    reg_txt = ' '.join(reg) if isinstance(reg, list) else reg
    shareholders = []
    for r in table_rows(tables, "No."):
        if len(r) >= 6 and r[1].strip():
            shareholders.append({"name": r[1].strip(), "id_or_uen": r[2].strip(), "nationality": r[3].strip(),
                                 "shares": r[4].strip(), "pct": r[5].strip() if len(r) > 5 else ""})
    directors = []
    for line in (get(rows, "Proposed Directors") or get(rows, "Current Directors") or "").split('\n'):
        if line.strip():
            f = [x.strip() for x in re.split(r'\s*\|\s*', line)]
            directors.append({"name": f[0], "id_no": f[1] if len(f) > 1 else "", "nationality": f[2] if len(f) > 2 else "",
                              "resident_or_appointed": f[3] if len(f) > 3 else ""})
    rels = [{"type": "director_of", "name": d["name"], "attributes": {"role": "director", "nominee": False}, "confidence": "unverified"} for d in directors]
    rels += [{"type": "shareholder_of", "name": s["name"], "attributes": {"shares": s["shares"], "share_class": "Ordinary", "currency": "SGD"}, "confidence": "unverified"} for s in shareholders]
    for s in shareholders:
        try:
            if float(s["pct"].replace('%', '')) >= 25: rels.append({"type": "controller_of", "name": s["name"], "attributes": {"basis": "shareholding", "pct": s["pct"]}, "confidence": "unverified"})
        except ValueError: pass
    ctrl = get(rows, "Any person (other than a shareholder", [])
    return {
        "organisation": org,
        "business": {"ssic_primary": ssic, "ssic_secondary": ssic2, "description": get(rows, "Brief Description"),
                     "countries_of_operation": get(rows, "Country/ies of Major Operation"),
                     "constitution": get(rows, "Constitution", []), "secretary": get(rows, "Company Secretary", [])},
        "capital": {"currency": get(rows, "Share Capital Currency", []), "paid_up": get(rows, "Total Issued") or get(rows, "Current Issued"),
                    "shares": get(rows, "Total Number of Shares"), "class": get(rows, "Class of Shares", []), "per_holder_note": get(rows, "Shares per class")},
        "addresses": [dict(kind="registered", **split_address(reg_txt))] if reg_txt and not reg_txt.lower().startswith("we do not") else [],
        "registered_office_from_aw": reg_txt.lower().startswith("we do not") if reg_txt else False,
        "contacts": [c for c in [
            {"kind": "email", "value": get(rows, "Company Contact Email") or get(rows, "Email Address"), "isPrimary": True},
            {"kind": "phone", "value": get(rows, "Company Contact Phone") or get(rows, "Phone Number")}] if c["value"]],
        "primary_contact": get(rows, "Primary Contact Person") or get(rows, "Authorised Representative"),
        "directors": directors, "md_ceo": get(rows, "Managing Director"), "shareholders": shareholders,
        "controllers_by_control": ctrl, "relationships": rels,
        "nominee_director": {"needed": any(o.lower().startswith("no") for o in get(rows, "At least one Singapore-resident", [])),
                             "authorised_person": get(rows, "If Assembly Works provides a nominee")},
    }, {
        "ownership_layers": get(rows, "Ownership Structure Layers", []), "uhc": get(rows, "Name & Country of Ultimate"),
        "sanctions": get(rows, "Is the entity, its UBO", []), "high_risk_countries": get(rows, "Does the entity deal", []),
        "pep": get(rows, "Is any director, shareholder or UBO a PEP", []), "pep_details": get(rows, "PEP Details"),
        "source_of_wealth": get(rows, "Source of Wealth"), "source_of_funds": get(rows, "Source of Funds"),
        "onboarding_mode": get(rows, "Onboarding Mode", []), "risk_rating": get(rows, "Computed Risk Rating", []),
        "approval": get(rows, "Approval Status", []),
    }

def main():
    args = [a for a in sys.argv[1:] if not a.startswith('-')]
    if not args: print(__doc__); sys.exit(1)
    title, rows, tables = read_form(args[0])
    t = title.upper()
    if "INDIVIDUAL" in t or "个人" in title: form = "individual"; crm, kyc = individual(rows)
    elif "NEW INCORPORATION" in t or "新公司注册" in title: form = "new_incorporation"; crm, kyc = company(rows, tables, True)
    elif "EXISTING COMPANY" in t or "现有公司" in title: form = "existing_company"; crm, kyc = company(rows, tables, False)
    elif "OVERSEAS" in t or "境外" in title: form = "overseas_corporate"; crm, kyc = company(rows, tables, False); crm["organisation"].update({"entityType": "foreign_company", "category": "foreign_entity"})
    elif "CORPORATE" in t or "公司客户" in title or "企业客户" in title:
        form = "corporate_customer"; crm, kyc = company(rows, tables, False)
        country = get(rows, "Country of Incorporation")
        crm["organisation"]["legalName"] = crm["organisation"].get("legalName") or get(rows, "Company Name")
        if country and not re.search(r"singapore|新加坡", country, re.I): crm["organisation"].update({"entityType": "foreign_company", "category": "foreign_entity"})
        crm["organisation"]["countryOfIncorporation"] = iso2(country) or country
    else: form = "unknown"; crm, kyc = {}, {}
    out = {"form": form, "source_file": str(args[0]), "crm": crm, "kyc": kyc, "raw": rows}
    js = json.dumps(out, ensure_ascii=False, indent=2)
    if "-o" in sys.argv: Path(sys.argv[sys.argv.index("-o") + 1]).write_text(js, encoding="utf-8"); print("written")
    else: print(js)

if __name__ == "__main__":
    main()
