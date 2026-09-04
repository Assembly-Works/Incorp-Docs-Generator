#!/usr/bin/env python3
"""
Assembly Works — Incorporation Document Generator (master orchestrator).

One JSON intake  ->  full incorporation pack + share certificates + statutory
registers, all stamped with an auto-running pack reference number.

Usage:
    python3 generate_all.py --intake client.json [--output-root /path/Generated]
                            [--counter /path/counter.json] [--config /path/config.json]

The intake JSON schema is documented in README inside the form. Minimum:
    {
      "company": {"name": "...", "reg_date": "2026-05-20", ...},
      "secretary": {"name": "LOO YUN HAW, JONATHAN"},
      "directors": [ ... ],
      "shareholders": [ ... ],
      "controllers": [ ... ],
      "nominee_director": {...}, "nominee_shareholder": {...}
    }
"""
from __future__ import annotations
import argparse
import calendar
import json
import re
import sys
from datetime import datetime, date
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from merge_engine import (  # noqa: E402
    merge_docx, read_paragraph_text_with_marker, find_unresolved_placeholders,
)
import registers as reg  # noqa: E402

from docx import Document  # noqa: E402
from docx.shared import Pt, Cm, RGBColor  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402

NAVY = RGBColor(0x1F, 0x33, 0x55)
GREY = RGBColor(0x59, 0x59, 0x59)

SECRETARY_DIRECTORY = {
    "LOO YUN HAW, JONATHAN": {
        "nric": "S8809748C",
        "address": "133, NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413",
        "nationality": "SINGAPOREAN",
    },
    "YEO SHINING": {
        "nric": "S9117160J",
        "address": "133, NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413",
        "nationality": "SINGAPOREAN",
    },
}
FORM45B_TEMPLATE_CURRENT = {
    "name": "LOO YUN HAW, JONATHAN",
    "nric": "S8809748C",
    "address": "133, NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413",
    "nationality": "SINGAPOREAN",
}

ID_LABELS = {
    "NRIC": "NRIC No.", "FIN": "FIN No.", "PASSPORT": "Passport No.",
    "UEN": "UEN", "COMPANY": "Company No.",
}

# ---- pack document specs (legacy per-doc templates) ----------------------- #
PACK = [
    {"id": "engagement", "file": "Engagement Letter - r3.docx",
     "out": "01 - Engagement Letter ({c}).docx", "suffix": "A"},
    {"id": "form45", "file": "Form 45 - Consent to act as Director.docx",
     "out": "02 - Form 45 - Consent to act as Director ({c}).docx", "suffix": "B",
     "per_director": True},
    {"id": "form45b", "file": "Form 45B - Consent to act as Secretary.docx",
     "out": "03 - Form 45B - Consent to act as Secretary ({c}).docx", "suffix": "C",
     "form45b": True},
    {"id": "firstdir", "file": "Resolutions Passed at First Director's Meeting.docx",
     "out": "04 - First Director's Meeting Resolutions ({c}).docx", "suffix": "D"},
    {"id": "dirreso", "file": "Director Reso (written means).docx",
     "out": "05 - Director Reso ({c}).docx", "suffix": "E"},
    {"id": "memreso", "file": "Member Reso (written means).docx",
     "out": "06 - Member Reso ({c}).docx", "suffix": "F"},
    {"id": "rorc", "file": "RORC Notice - New r1.docx",
     "out": "07 - RORC Notice ({c}).docx", "suffix": "G"},
    {"id": "nominee", "file": "Nominee Director Agreement - r4.docx",
     "out": "08 - Nominee Director Agreement ({c}).docx", "suffix": "H",
     "nominee_only": True},
]


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #
def sanitize(s: str) -> str:
    s = (s or "").strip()
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", s)
    s = re.sub(r"\s+", " ", s)
    return s.rstrip(". ")


def parse_date(s):
    if not s:
        return None
    if isinstance(s, (datetime, date)):
        return s if isinstance(s, date) else s.date()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d %B %Y", "%d %b %Y"):
        try:
            return datetime.strptime(str(s).strip(), fmt).date()
        except ValueError:
            continue
    return None


def fmt_date(d):
    return d.strftime("%-d %B %Y") if d else ""


def compute_fye(reg_date):
    """AW rule: first FYE = last day of (incorp month - 1) in (incorp year + 1)."""
    if not reg_date:
        return None, None
    m = reg_date.month - 1
    y = reg_date.year + 1
    if m == 0:
        m = 12
        y = reg_date.year  # prior month is Dec of incorporation year
    last = calendar.monthrange(y, m)[1]
    fye = date(y, m, last)
    return fmt_date(fye), fye.strftime("%-d %B")


def join_names(names):
    names = [n for n in names if n]
    if len(names) <= 1:
        return names[0] if names else ""
    if len(names) == 2:
        return " and ".join(names)
    return ", ".join(names[:-1]) + ", and " + names[-1]


def next_pack_ref(counter_path: Path, year: int):
    data = {"counter": 0}
    if counter_path.exists():
        try:
            data = json.loads(counter_path.read_text())
        except Exception:
            pass
    data["counter"] = int(data.get("counter", 0)) + 1
    counter_path.write_text(json.dumps(data, indent=2))
    return f"AW-{year}-{data['counter']:04d}", data["counter"]


def stamp_footer(path: Path, ref_text: str):
    """Add a right-aligned reference line to the document footer."""
    try:
        doc = Document(str(path))
        for section in doc.sections:
            footer = section.footer
            footer.is_linked_to_previous = False
            p = footer.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            run = p.add_run(ref_text)
            run.italic = True
            run.font.size = Pt(8)
            run.font.color.rgb = GREY
        doc.save(str(path))
    except Exception as e:
        print(f"    (footer stamp skipped for {path.name}: {e})", file=sys.stderr)


def build_form45b_reps(values, template_path):
    reps = {}
    new_company = (values.get("Company_Name") or "").strip()
    if new_company:
        txt = read_paragraph_text_with_marker(template_path, "Name of Company")
        if txt:
            m = re.search(r"Name of Company\s*:\s*(.+?)\s*$", txt, flags=re.I)
            cur = m.group(1).strip() if m else None
            if cur and cur.lower() != "name" and cur != new_company:
                reps[cur] = new_company
    sec_name = (values.get("Secretary_Name") or "").strip()
    sec = SECRETARY_DIRECTORY.get(sec_name)
    if sec:
        cur = FORM45B_TEMPLATE_CURRENT
        if cur["name"] != sec_name:
            reps[cur["name"]] = sec_name
        if cur["nric"] != sec["nric"]:
            reps[cur["nric"]] = sec["nric"]
        if cur["address"] != sec["address"]:
            reps[cur["address"]] = sec["address"]
        if cur["nationality"] != sec["nationality"]:
            reps[cur["nationality"]] = sec["nationality"]
    elif sec_name and sec_name != FORM45B_TEMPLATE_CURRENT["name"]:
        reps[FORM45B_TEMPLATE_CURRENT["name"]] = sec_name
    return reps or None


def build_form45_reps(director: dict, template_path: Path):
    """Form 45 has the director's address / ID / nationality as hardcoded text
    (left over from the last manual edit). Detect the current template values
    and replace them with this director's intake details."""
    director = director or {}
    reps = {}

    def cur(label):
        txt = read_paragraph_text_with_marker(template_path, label)
        if not txt:
            return None
        m = re.search(re.escape(label) + r"\s*:?\s*(.+?)\s*$", txt)
        return m.group(1).strip() if m else None

    a = cur("Address:")
    if a and director.get("address") and a != director["address"]:
        reps[a] = director["address"]
    n = cur("NRIC/Passport No:")
    if n and director.get("id_no") and n != director["id_no"]:
        reps[n] = director["id_no"]
    nat = cur("Nationality:")
    if nat and director.get("nationality") and nat.upper() != director["nationality"].upper():
        reps[nat] = director["nationality"].upper()
    return reps or None


def derive_controllers(data):
    """RORC rule: a registrable controller is a shareholder holding >= 25% of the
    shares. Auto-derived from the shareholder list so it never needs to be entered
    manually. Nationality is looked up from the director list when the shareholder
    is also a director."""
    shareholders = data.get("shareholders", [])
    total = data.get("company", {}).get("total_shares")
    try:
        total = float(total)
    except (TypeError, ValueError):
        total = 0.0
    if not total:
        total = sum(float(s.get("shares") or 0) for s in shareholders)
    dir_nat = {}
    for d in data.get("directors", []):
        if d.get("id_no"):
            dir_nat[d["id_no"].upper()] = d.get("nationality", "")
        if d.get("name"):
            dir_nat.setdefault(d["name"].upper(), d.get("nationality", ""))
    controllers = []
    for s in shareholders:
        shares = float(s.get("shares") or 0)
        if total and (shares / total) >= 0.25:
            nat = (s.get("nationality")
                   or dir_nat.get((s.get("id_no") or "").upper())
                   or dir_nat.get((s.get("name") or "").upper()) or "")
            controllers.append({
                "name": s.get("name", ""), "address": s.get("address", ""),
                "nationality": nat, "id_no": s.get("id_no", ""),
                "type": s.get("id_type", ""),
            })
    return controllers


def add_secondary_activity_row(path, ssic2, desc2):
    """Append a second row (secondary SSIC + activity) to the business-activities
    table in the First Directors' Resolution. Only called when a secondary
    activity exists, so the row never appears for single-activity companies."""
    import copy
    from docx import Document as _Doc
    from docx.table import _Row
    doc = _Doc(path)
    for tbl in doc.tables:
        if len(tbl.rows) >= 2:
            h0 = tbl.rows[0].cells[0].text.upper()
            h1 = tbl.rows[0].cells[1].text.upper()
            if "SSIC" in h0 and "ACTIV" in h1:
                data_row = tbl.rows[1]
                new_tr = copy.deepcopy(data_row._tr)
                data_row._tr.addnext(new_tr)
                nr = _Row(new_tr, tbl)
                nr.cells[0].text = str(ssic2 or "")
                nr.cells[1].text = str(desc2 or "")
                doc.save(path)
                return True
    return False


def build_cover_sheet(data, pack_ref, manifest, out_path):
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)

    t = doc.add_paragraph()
    r = t.add_run("ASSEMBLY WORKS")
    r.bold = True
    r.font.size = Pt(12)
    r.font.color.rgb = NAVY

    h = doc.add_paragraph()
    rh = h.add_run("INCORPORATION DOCUMENT PACK")
    rh.bold = True
    rh.font.size = Pt(18)
    rh.font.color.rgb = NAVY

    c = data["company"]
    info = doc.add_paragraph()
    info.add_run(c["name"]).bold = True
    doc.add_paragraph(f"Pack Reference:  {pack_ref}").runs[0].bold = True
    doc.add_paragraph(f"Registered office:  {c.get('registered_office','')}")
    doc.add_paragraph(f"Incorporation date:  {c.get('reg_date_fmt','')}")
    doc.add_paragraph(f"Financial year end (first):  {c.get('fye_first','')}")
    doc.add_paragraph(f"Recurring FYE:  {c.get('fye_ddmmm','')}")
    doc.add_paragraph(f"Company secretary:  {data['secretary']['name']}")
    doc.add_paragraph()

    cap = doc.add_paragraph()
    cap.add_run("Documents in this pack").bold = True
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    for i, txt in enumerate(["Ref", "Document", "Notes"]):
        hdr[i].paragraphs[0].add_run(txt).bold = True
    for item in manifest:
        cells = table.add_row().cells
        cells[0].text = item["ref"]
        cells[1].text = item["name"]
        cells[2].text = item.get("note", "")

    doc.add_paragraph()
    f = doc.add_paragraph()
    fr = f.add_run("Every document in this pack carries the pack reference above. "
                   "This cover sheet is generated automatically; do not edit the reference manually.")
    fr.italic = True
    fr.font.size = Pt(9)
    fr.font.color.rgb = GREY
    doc.save(str(out_path))


# --------------------------------------------------------------------------- #
# main
# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--intake", required=True)
    ap.add_argument("--config", default=str(HERE / "config.json"))
    ap.add_argument("--counter", default=str(HERE / "counter.json"))
    ap.add_argument("--output-root", default="")
    ap.add_argument("--pack-ref", default="", help="override auto ref (for re-runs)")
    args = ap.parse_args()

    cfg_path = Path(args.config).resolve()
    cfg = json.loads(cfg_path.read_text())
    cfg_dir = cfg_path.parent

    def _resolve(p):
        pp = Path(p)
        return pp if pp.is_absolute() else (cfg_dir / pp).resolve()

    pack_dir = _resolve(cfg["pack_template_dir"])
    sharecert_tpl = _resolve(cfg["sharecert_template"])
    output_root = Path(args.output_root).resolve() if args.output_root else _resolve(cfg["output_root"])

    data = json.loads(Path(args.intake).read_text())
    company = data["company"]["name"].strip()
    if not company:
        print("ERROR: company.name is required", file=sys.stderr)
        return 1

    # Blank UEN at incorporation -> show an underline fill-in line instead of nothing.
    if not (data["company"].get("uen") or "").strip():
        data["company"]["uen"] = "______________"

    # ---- secretary default ----
    data.setdefault("secretary", {}).setdefault("name", "LOO YUN HAW, JONATHAN")

    # ---- dates + FYE ----
    reg_date = parse_date(data["company"].get("reg_date"))
    data["company"]["reg_date_fmt"] = fmt_date(reg_date)
    if data["company"].get("fye_first") and data["company"].get("fye_ddmmm"):
        fye_first = data["company"]["fye_first"]
        fye_ddmmm = data["company"]["fye_ddmmm"]
    else:
        fye_first, fye_ddmmm = compute_fye(reg_date)
        data["company"]["fye_first"] = fye_first
        data["company"]["fye_ddmmm"] = fye_ddmmm

    # ---- pack reference (auto running) ----
    year = reg_date.year if reg_date else datetime.now().year
    if args.pack_ref:
        pack_ref = args.pack_ref
    else:
        pack_ref, _ = next_pack_ref(Path(args.counter), year)

    out_dir = output_root / f"{pack_ref} - {sanitize(company)}"
    out_dir.mkdir(parents=True, exist_ok=True)

    # ---- local director rule ----
    directors = data.get("directors", [])
    nd = data.get("nominee_director") or {}
    has_local = any((d.get("id_type", "").upper() in ("NRIC", "FIN")) for d in directors)
    nominee_required = bool(nd.get("name")) or bool(nd.get("required"))
    local_ok = has_local or nominee_required

    # ---- flat MERGEFIELD dict for pack docs ----
    director_names = [d.get("name", "") for d in directors if d.get("name")]
    shareholders = data.get("shareholders", [])
    first_sh = shareholders[0] if shareholders else {}
    sum_shares = sum(int(s.get("shares") or 0) for s in shareholders)
    company_total = data["company"].get("total_shares")
    if company_total not in (None, ""):
        total_ordinary = company_total
    else:
        total_ordinary = sum_shares or ""
    paid_currency = data["company"].get("paid_up_currency", "SGD")
    # Paid-up capital amount is independent of the share count.
    paid_amount = data["company"].get("paid_up_amount", "")

    mf = {
        "Company_Name": company,
        "Company_UEN": data["company"].get("uen", ""),
        "Director_Name": " / ".join(director_names),  # '/' = multi-director
        "Secretary_Name": data["secretary"]["name"],
        "Shareholder_Name": first_sh.get("name", ""),
        "Paid_Up_Capital_Currency": paid_currency,
        "Paid_Up_Capital_Amt": str(paid_amount),
        "Ordinary_Shares_Alloted": str(total_ordinary),
        "Preference_Shares_Alloted": data["company"].get("preference_shares", "Nil"),
        "Registered_Address": data["company"].get("registered_office", ""),
        "SSIC_Code": data["company"].get("ssic_primary", ""),
        "Business_Activities": data["company"].get("ssic_primary_desc", ""),
        "FYE_first": fye_first or "",
        "FYE_day_and_month": fye_ddmmm or "",
        "Nominee_Director_Name": nd.get("name", "") if nominee_required else "",
        "Nominee_Director_NRIC": nd.get("id_no", "") if nominee_required else "",
        "Nominee_Director_Address": nd.get("address", "") if nominee_required else "",
    }

    manifest = []
    ok = fail = skip = 0
    safe_company = sanitize(company)
    print(f"Generating pack {pack_ref} for {company}")
    print(f"  Output: {out_dir}\n")

    # ---------- 1) pack documents ----------
    for spec in PACK:
        tpath = pack_dir / spec["file"]
        if spec.get("nominee_only") and not nominee_required:
            print(f"  [SKIP] {spec['id']} (no nominee director)")
            skip += 1
            continue
        if not tpath.exists():
            print(f"  [ERR] template missing: {spec['file']}", file=sys.stderr)
            fail += 1
            continue

        # Form 45 -> one per director
        if spec.get("per_director") and len(director_names) > 1:
            for idx, dname in enumerate(director_names, start=1):
                sub = chr(ord('a') + idx - 1)
                vals = {**mf, "Director_Name": dname}
                dreps = build_form45_reps(directors[idx - 1] if idx - 1 < len(directors) else {}, tpath)
                name = f"02{sub} - Form 45 - Consent to act as Director ({sanitize(dname)}) ({safe_company}).docx"
                op = out_dir / name
                try:
                    merge_docx(tpath, op, vals, text_replacements=dreps)
                    stamp_footer(op, f"Pack Ref: {pack_ref}-{spec['suffix']}{idx}")
                    print(f"  [OK]  {name}")
                    manifest.append({"ref": f"{pack_ref}-{spec['suffix']}{idx}", "name": name,
                                     "note": f"Director: {dname}"})
                    ok += 1
                except Exception as e:
                    print(f"  [ERR] {name}: {e}", file=sys.stderr)
                    fail += 1
            continue

        # Form 45 single director -> friendly join for others
        vals = dict(mf)
        if spec["id"] != "form45":
            vals["Director_Name"] = join_names(director_names)
        else:
            vals["Director_Name"] = director_names[0] if director_names else ""

        reps = None
        if spec.get("form45b"):
            reps = build_form45b_reps(vals, tpath)
        elif spec["id"] == "form45":
            reps = build_form45_reps(directors[0] if directors else {}, tpath)
        name = spec["out"].format(c=safe_company)
        op = out_dir / name
        try:
            merge_docx(tpath, op, vals, text_replacements=reps)
            stamp_footer(op, f"Pack Ref: {pack_ref}-{spec['suffix']}")
            print(f"  [OK]  {name}")
            manifest.append({"ref": f"{pack_ref}-{spec['suffix']}", "name": name, "note": ""})
            ok += 1
        except Exception as e:
            print(f"  [ERR] {name}: {e}", file=sys.stderr)
            fail += 1

    # ---------- secondary business activity (First Directors' Resolution) ----------
    ssic2 = data["company"].get("ssic_secondary", "")
    desc2 = data["company"].get("ssic_secondary_desc", "")
    if ssic2 or desc2:
        fdr_path = out_dir / (f"04 - First Director's Meeting Resolutions ({safe_company}).docx")
        if fdr_path.exists():
            try:
                if add_secondary_activity_row(str(fdr_path), ssic2, desc2):
                    print("  [OK]  secondary business activity row added to First Directors' Resolution")
            except Exception as e:
                print(f"  [WARN] secondary activity row not added: {e}", file=sys.stderr)

    # ---------- 2) share certificates (one per shareholder) ----------
    share_register_rows = []
    for idx, sh in enumerate(shareholders, start=1):
        id_type = (sh.get("id_type", "NRIC") or "NRIC").upper()
        label = ID_LABELS.get(id_type, "NRIC No.")
        cert_vals = {
            "Company_Name": company,
            "Company_UEN": data["company"].get("uen", ""),
            "Share_Issued_to": sh.get("name", ""),
            "Identification_type": label,
            "Identification_Number": sh.get("id_no", ""),
            "Address": sh.get("address", ""),
            "No_of_Shares": f"{int(sh.get('shares') or 0):,}",
            "Certificate_No": str(idx),
            "Class": sh.get("class", "ORDINARY"),
        }
        name = f"09{chr(ord('a')+idx-1)} - Share Certificate No {idx} ({sanitize(sh.get('name',''))}) ({safe_company}).docx"
        op = out_dir / name
        try:
            merge_docx(sharecert_tpl, op, cert_vals)
            stamp_footer(op, f"Pack Ref: {pack_ref}-SC{idx}")
            print(f"  [OK]  {name}")
            manifest.append({"ref": f"{pack_ref}-SC{idx}", "name": name,
                             "note": f"{sh.get('shares','')} {sh.get('class','ORDINARY')} shares"})
            ok += 1
            share_register_rows.append([idx, sh.get("class", "ORDINARY"), sh.get("shares", ""),
                                        company, data["company"].get("uen", ""), sh.get("name", ""),
                                        label, sh.get("id_no", ""), sh.get("address", ""),
                                        data["company"].get("reg_date_fmt", ""), "Active"])
        except Exception as e:
            print(f"  [ERR] {name}: {e}", file=sys.stderr)
            fail += 1

    # ---------- 3) statutory registers ----------
    # RORC auto-detection: registrable controllers are the shareholders
    # holding >= 25% of shares. Always computed - no manual entry needed.
    data["controllers"] = derive_controllers(data)
    # default controller date_became = incorporation date
    for c in data.get("controllers", []):
        c.setdefault("date_became", data["company"].get("reg_date_fmt", ""))
    try:
        p = out_dir / f"10 - Register of Registrable Controllers ({safe_company}).docx"
        reg.build_rorc(data, str(p), pack_ref)
        print(f"  [OK]  {p.name}")
        manifest.append({"ref": f"{pack_ref}-RORC", "name": p.name,
                         "note": f"{len(data.get('controllers', []))} controller(s)"})
        ok += 1
    except Exception as e:
        print(f"  [ERR] RORC register: {e}", file=sys.stderr)
        fail += 1

    if nominee_required:
        try:
            nd.setdefault("date_became", data["company"].get("reg_date_fmt", ""))
            p = out_dir / f"11 - Register of Nominee Directors ({safe_company}).docx"
            reg.build_rond(data, str(p), pack_ref)
            print(f"  [OK]  {p.name}")
            manifest.append({"ref": f"{pack_ref}-ROND", "name": p.name, "note": ""})
            ok += 1
        except Exception as e:
            print(f"  [ERR] ROND register: {e}", file=sys.stderr)
            fail += 1
    else:
        print("  [SKIP] Register of Nominee Directors (no nominee director)")
        skip += 1

    ns = data.get("nominee_shareholder") or {}
    if ns.get("name") or ns.get("required"):
        try:
            ns.setdefault("date_became", data["company"].get("reg_date_fmt", ""))
            p = out_dir / f"12 - Register of Nominee Shareholders ({safe_company}).docx"
            reg.build_rons(data, str(p), pack_ref)
            print(f"  [OK]  {p.name}")
            manifest.append({"ref": f"{pack_ref}-RONS", "name": p.name, "note": ""})
            ok += 1
        except Exception as e:
            print(f"  [ERR] RONS register: {e}", file=sys.stderr)
            fail += 1
    else:
        print("  [SKIP] Register of Nominee Shareholders (no nominee shareholder)")
        skip += 1

    # (Pack Cover Sheet removed per AW request - packs no longer include 00 - Pack Cover Sheet.)

    # ---------- integrity scan: leftover merge placeholders ----------
    placeholder_hits = {}
    for f in sorted(out_dir.glob("*.docx")):
        hits = find_unresolved_placeholders(f)
        if hits:
            placeholder_hits[f.name] = hits
    if placeholder_hits:
        print("\n  [WARN] Unresolved merge placeholders detected "
              "(check these before sending the pack):")
        for fn, hits in placeholder_hits.items():
            print(f"    - {fn}: {', '.join(hits)}")
    else:
        print("\n  Integrity scan: no unresolved merge placeholders.")

    # ---------- result ----------
    summary = {
        "pack_ref": pack_ref, "company": company, "output_dir": str(out_dir),
        "ok": ok, "failed": fail, "skipped": skip,
        "local_director_ok": local_ok, "nominee_required": nominee_required,
        "fye_first": fye_first, "fye_ddmmm": fye_ddmmm,
        "n_directors": len(director_names), "n_shareholders": len(shareholders),
        "n_controllers": len(data.get("controllers", [])),
        "manifest": manifest,
        "unresolved_placeholders": placeholder_hits,
    }
    print(f"\nSummary: {ok} ok, {fail} failed, {skip} skipped.")
    print(f"Local director rule satisfied: {local_ok}")
    print("RESULT_JSON:", json.dumps(summary))
    return 0 if fail == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
