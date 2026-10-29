#!/usr/bin/env python3
"""AW CRM record -> Incorporation Docs Generator intake (a "Restore" file).

Usage:
    python3 tools/crm_to_intake.py crm_export.json [-o "AW Incorporations - COMPANY (from CRM).json"]

Input: one JSON file holding the raw CRM tool results for the company —
    {
      "customer":  <result of crm_get_customer(partyId)>,
      "persons":   { "<partyId>": <result of crm_get_person_details(partyId)>, ... },
      "addresses": { "<partyId>": <result of crm_list_addresses(partyId)>, ... },
      "capital":   { "currency": "SGD", "paid_up_amount": "10,000.00" }        # optional — the CRM has no capital field
    }
Claude gathers those with the AW CRM tools (the generator cannot call the CRM itself; the
aw-register API may later). Identity numbers and dates of birth come back MASKED from the CRM —
they are left blank in the intake and listed under "to_key_by_hand" in the status line.

Output: a file in the generator's "Back up to a file" format with one company in it. In the
generator click Restore (left rail), pick the file, then open the company from the list: every
field, director, shareholder, nominee and secretary is pre-filled from the CRM. Nothing is sent
back to the CRM by this script.
"""
import json, re, sys, uuid
from datetime import datetime, timezone
from pathlib import Path

ISO2_TO_NATIONALITY = {
    "SG": "SINGAPOREAN", "MY": "MALAYSIAN", "CN": "CHINESE", "HK": "HONG KONG SAR", "TW": "TAIWANESE", "IN": "INDIAN",
    "ID": "INDONESIAN", "JP": "JAPANESE", "KR": "KOREAN", "TH": "THAI", "VN": "VIETNAMESE", "PH": "FILIPINO",
    "AU": "AUSTRALIAN", "NZ": "NEW ZEALANDER", "GB": "BRITISH", "US": "AMERICAN", "CA": "CANADIAN", "DE": "GERMAN",
    "FR": "FRENCH", "NL": "DUTCH", "CH": "SWISS", "RU": "RUSSIAN", "IT": "ITALIAN", "ES": "SPANISH", "SE": "SWEDISH",
    "NO": "NORWEGIAN", "IL": "ISRAELI", "BR": "BRAZILIAN", "ZA": "SOUTH AFRICAN", "NG": "NIGERIAN", "KH": "CAMBODIAN",
    "MM": "MYANMAR", "LK": "SRI LANKAN", "BD": "BANGLADESHI", "PK": "PAKISTANI", "NP": "NEPALESE", "AE": "EMIRATI",
}
ID_TYPE = {"nric": "NRIC", "fin": "FIN", "passport": "Passport", "other": "Other"}
# The generator's own secretary / nominee directory (AW_OFFICERS in the HTML) — mirrored here so a
# nominee or secretary who is one of the firm's officers is filled the way the generator would.
AW_OFFICERS = {
    "LOO YUN HAW, JONATHAN": {"id_no": "S8809748C", "nationality": "SINGAPOREAN", "address": "133 NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413"},
    "YEO SHINING": {"id_no": "", "nationality": "SINGAPOREAN", "address": "133 NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413"},
}
MASKED = re.compile(r'\*')

def clean(v):
    """A masked CRM value ('5****0474', '1981-**-**') is not data."""
    if v is None: return ""
    v = str(v)
    return "" if MASKED.search(v) else v

def nationality(p):
    code = (p or {}).get("nationality") or ""
    return ISO2_TO_NATIONALITY.get(code.upper(), code.upper())

def addr_text(addrs, kinds):
    for kind in kinds:
        for a in addrs or []:
            if (a.get("kind") or a.get("addressKind")) == kind and not a.get("validTo"):
                parts = [a.get("line1"), a.get("line2"), a.get("unit")]
                s = ", ".join(x for x in parts if x)
                pc = a.get("postalCode"); c = a.get("country")
                if pc: s += f" Singapore {pc}" if (c in (None, "SG")) else f" {pc}"
                if c and c != "SG": s += f", {c}"
                return s.strip()
    return ""

def contact(contacts, kind):
    for c in contacts or []:
        if c.get("kind") == kind and c.get("value"): return c["value"]
        p = c.get("person") or {}
        if kind == "email" and p.get("email"): return p["email"]
        if kind == "phone" and p.get("phone"): return p["phone"]
    return ""

def person_row(pid, persons, addresses, extra=None):
    p = persons.get(pid, {}) or {}
    idt = ID_TYPE.get(p.get("idType") or "", "") or ("Passport" if p.get("passportNumber") else ("NRIC" if (p.get("residencyStatus") in ("citizen", "pr")) else ("FIN" if p.get("residencyStatus") in ("ep", "sp", "wp", "dp", "ltvp") else "Passport")))
    idno = clean(p.get("idNumber")) or (clean(p.get("passportNumber")) if idt == "Passport" else "")
    row = {"name": p.get("fullNameOfficial") or p.get("displayName") or "", "id_type": idt,
           "id_no": idno, "nationality": nationality(p), "dob": clean(p.get("dateOfBirth")),
           "address": addr_text(addresses.get(pid), ["residential", "alternate", "mailing", "registered"]),
           "email": contact(p.get("contactChannels") or p.get("contacts"), "email"),
           "contact": contact(p.get("contactChannels") or p.get("contacts"), "phone")}
    off = AW_OFFICERS.get(row["name"].upper())
    if off:
        for k, v in off.items():
            if v and not row.get(k): row[k] = v
    if extra: row.update(extra)
    return row

def build(exp):
    cust = exp["customer"]; org = cust.get("organisation") or {}; persons = exp.get("persons") or {}
    addresses = exp.get("addresses") or {}; capital = exp.get("capital") or {}
    pid = (cust.get("party") or {}).get("id") or org.get("partyId")
    rels = cust.get("relationships") or []
    missing = []

    directors, nominee, secretary, shareholders = [], None, None, []
    for r in rels:
        if r.get("validTo"): continue
        t, other, a = r.get("type"), r.get("otherPartyId"), r.get("attributes") or {}
        if t == "director_of":
            row = person_row(other, persons, addresses, {"is_md": a.get("role") == "managing_director", "is_ceo": a.get("role") == "ceo"})
            if a.get("nominee") and row["name"].upper() in AW_OFFICERS: nominee = row
            else: directors.append(row)
        elif t == "secretary_of":
            secretary = person_row(other, persons, addresses)
        elif t == "shareholder_of":
            corp = (r.get("otherKind") == "organisation")
            row = person_row(other, persons, addresses)
            row.update({"holder_type": "Corporate" if corp else "Individual", "shares": a.get("shares") or "",
                        "class": (a.get("share_class") or "ORDINARY").upper(), "currency": (a.get("currency") or capital.get("currency") or "SGD").upper(),
                        "amount": a.get("amount_paid") or "", "legal_form": "", "register_name": ""})
            if corp: row["id_no"] = row["id_no"] or (r.get("otherUen") or "")
            shareholders.append(row)
    for row in directors + shareholders + ([nominee] if nominee else []):
        if row["name"].upper() in AW_OFFICERS: continue
        if not row.get("id_no"): missing.append(f"{row['name']}: ID number")
        if not row.get("dob") and row in directors: missing.append(f"{row['name']}: date of birth")
        if not row.get("address"): missing.append(f"{row['name']}: address")

    total_shares = sum(int(str(s["shares"]).replace(",", "")) for s in shareholders if str(s["shares"]).replace(",", "").isdigit())
    fye = ""
    if org.get("fyeMonth") and org.get("fyeDay"):
        y = (org.get("incorporationDate") or datetime.now().strftime("%Y-%m-%d"))[:4]
        fye = f"{y}-{int(org['fyeMonth']):02d}-{int(org['fyeDay']):02d}"
    fields = {
        "company_name": org.get("legalName") or (cust.get("party") or {}).get("displayName") or "",
        "uen": org.get("uen") or "", "reg_date": org.get("incorporationDate") or "",
        "reg_office": addr_text(addresses.get(pid), ["registered", "business"]),
        "ssic1": (org.get("ssicPrimary") or "").split(" ")[0], "ssic1d": " ".join((org.get("ssicPrimary") or "").split(" ")[1:]),
        "ssic2": (org.get("ssicSecondary") or "").split(" ")[0], "ssic2d": " ".join((org.get("ssicSecondary") or "").split(" ")[1:]),
        "cur": capital.get("currency") or "SGD", "shares_total": str(total_shares) if total_shares else "",
        "amt": capital.get("paid_up_amount") or "",
        "constitution": "custom" if org.get("constitutionType") == "custom" else "model",
        "co_email": contact(cust.get("contacts"), "email"), "co_phone": contact(cust.get("contacts"), "phone"),
        "fye_date": org.get("firstFyeDate") or fye,
        "nd_on": bool(nominee), "ns_on": False,
    }
    if secretary:
        if secretary["name"].upper() in AW_OFFICERS: fields["secretary"] = secretary["name"].upper()
        else:
            fields.update({"secretary": "__manual__", "sec_name": secretary["name"], "sec_idtype": secretary["id_type"], "sec_id": secretary["id_no"],
                           "sec_nat": secretary["nationality"], "sec_addr": secretary["address"], "sec_email": secretary["email"], "sec_contact": secretary["contact"]})
    if nominee:
        fields.update({"nd_pick": nominee["name"].upper(), "nd_name": nominee["name"].upper(), "nd_id": nominee["id_no"], "nd_addr": nominee["address"], "nd_nat_own": nominee["nationality"]})
        # the authorised person defaults to the first substantive director, else the first individual shareholder
        cands = directors or [s for s in shareholders if s.get("holder_type") != "Corporate"]
        if cands:
            d = cands[0]; fields.update({"nd_nom": d["name"], "nd_nomid": d["id_no"], "nd_nat": d["nationality"], "nd_nomaddr": d["address"]})
    if not fields["reg_office"]: missing.append("registered office address")
    if not fields["amt"]: missing.append("paid-up capital (not held in the CRM)")

    now = datetime.now(timezone.utc).isoformat()
    rec = {"id": "crm-" + (pid or uuid.uuid4().hex), "entity": "pte", "name": fields["company_name"],
           "status": "inc" if org.get("uen") and org.get("incorporationDate") else "draft",
           "ref": "", "uen": org.get("uen") or "", "incorp_date": org.get("incorporationDate") or "",
           "created": now, "updated": now,
           "snap": {"v": 2, "entity": "pte", "fields": fields,
                    "rows": {"dir": directors, "off": [], "sh": shareholders, "ctrl": []}, "data": None},
           "data": None, "source": {"crm_party_id": pid, "pulled": now, "to_key_by_hand": sorted(set(missing)),
                                     # what the CRM filled — the generator tints these until someone edits them
                                     "crm_fields": [k for k, v in fields.items() if v not in ("", None, False)],
                                     "crm_rows": {"dir": len(directors), "sh": len(shareholders)}}}
    return {"kind": "aw-company-register", "schema": 1, "saved": now, "companies": [rec]}

def main():
    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    if not args: print(__doc__); sys.exit(1)
    exp = json.loads(Path(args[0]).read_text(encoding="utf-8"))
    out = build(exp)
    name = out["companies"][0]["name"] or "company"
    dst = Path(sys.argv[sys.argv.index("-o") + 1]) if "-o" in sys.argv else Path(args[0]).with_name(f"AW Incorporations - {name} (from CRM).json")
    dst.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"written: {dst}")
    print("to key by hand:", ", ".join(out["companies"][0]["source"]["to_key_by_hand"]) or "nothing")

if __name__ == "__main__":
    main()
