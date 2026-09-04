#!/usr/bin/env python3
"""
Assembly Works - Spreadsheet-driven runner for the incorporation generators.

Reads one record straight from the intake spreadsheet, builds the JSON intake
that generate_all.py (Pte Ltd) or generate_sp.py (Sole Proprietorship) expects,
validates it, and dispatches to the right generator. This closes the gap the
June-2026 audit flagged (C1): the live spreadsheet schema and the generator's
JSON intake had drifted apart, so a human had to hand-build the JSON.

Examples
--------
    # list what's available in each sheet
    python3 run_from_sheet.py --entity pte --list
    python3 run_from_sheet.py --entity sp  --list

    # generate a Pte Ltd pack for a named company
    python3 run_from_sheet.py --entity pte --company "ACME PTE. LTD." \
        --output-root "../Generated/_review"

    # generate a Sole Prop pack by 1-based data row
    python3 run_from_sheet.py --entity sp --row 1

    # just preview the intake JSON that would be generated
    python3 run_from_sheet.py --entity pte --company "ACME PTE. LTD." --dry-run

Notes
-----
* The Pte Ltd sheet has NO share-capital columns, so paid-up capital / share
  count are supplied via defaults (SGD 1,000 / 1,000 ordinary shares) or the
  --paid-up-amount / --total-shares flags. The runner prints a clear notice
  when it falls back to defaults.
* Passthrough flags (--output-root, --output-dir, --counter, --pack-ref) are
  forwarded verbatim to the underlying generator.
"""
from __future__ import annotations
import argparse
import json
import re
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent

def _default_sheet(entity):
    """Resolve the intake spreadsheet in either the project layout
    (../Data..., ../Templates/pack-sp/...) or the packaged-skill layout (../assets/...)."""
    cands = {
        "pte": ["../Data - Pte Ltd Incorp.xlsx",
                "../assets/Data - Pte Ltd Incorp v2.xlsx",
                "../assets/Data - Pte Ltd Incorp.xlsx"],
        "sp":  ["../Templates/pack-sp/SP Incorp Data.xlsx",
                "../assets/SP Incorp Data.xlsx",
                "../Templates/pack-sp/SP Incorp Data (sample).xlsx"],
    }[entity]
    for c in cands:
        cp = (HERE / c).resolve()
        if cp.exists():
            return cp
    return (HERE / cands[0]).resolve()
DEFAULT_REG_OFFICE = "2 Havelock Road, #07-13, Havelock II, Singapore 059763"


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #
def detect_id_type(id_no: str) -> str:
    """Best-effort pass-type detection from an ID string."""
    s = (id_no or "").strip().upper()
    if not s:
        return "NRIC"
    if re.fullmatch(r"[ST]\d{7}[A-Z]", s):
        return "NRIC"
    if re.fullmatch(r"[FGM]\d{7}[A-Z]", s):
        return "FIN"
    if re.fullmatch(r"\d{9,10}[A-Z]?", s) or re.fullmatch(r"T\d{2}[A-Z]{2}\d{4}[A-Z]", s):
        return "UEN"
    return "PASSPORT"


def load_rows(sheet_path: Path):
    import openpyxl
    wb = openpyxl.load_workbook(sheet_path, data_only=True)
    # Pte sheet has a named "Incorporations" tab; SP uses the first sheet.
    ws = wb["Incorporations"] if "Incorporations" in wb.sheetnames else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    records = []
    for r in rows[1:]:
        rec = {header[i]: r[i] for i in range(len(header))}
        records.append(rec)
    return header, records


def _clean(v):
    if v is None:
        return ""
    return str(v).strip()


def _clean_date(v):
    """Normalise a spreadsheet date cell to YYYY-MM-DD (strip any time component)."""
    s = _clean(v)
    return s.split(" ")[0].split("T")[0] if s else ""


def pick_record(records, key_col, company, row, entity):
    """Select a record by --company (name match) or --row (1-based)."""
    if row is not None:
        if row < 1 or row > len(records):
            sys.exit(f"ERROR: --row {row} out of range (1..{len(records)}).")
        return records[row - 1]
    if company:
        want = company.strip().lower()
        for rec in records:
            if _clean(rec.get(key_col)).lower() == want:
                return rec
        # loose contains-match fallback
        for rec in records:
            if want in _clean(rec.get(key_col)).lower():
                return rec
        sys.exit(f"ERROR: no {entity} record matching company '{company}'.")
    sys.exit("ERROR: provide --company or --row to select a record.")


# --------------------------------------------------------------------------- #
# intake builders
# --------------------------------------------------------------------------- #
def build_pte_intake(rec, args, notices):
    name = _clean(rec.get("Company_Name"))
    director_field = _clean(rec.get("Director_Name")) or _clean(rec.get("Director_Name_List"))
    director_names = [n.strip() for n in director_field.split("/") if n.strip()]
    dir_nric = _clean(rec.get("Director_NRIC"))
    dir_addr = _clean(rec.get("Director_Address"))
    dir_nat = _clean(rec.get("Director_Nationality")) or "Singaporean"

    directors = []
    for i, dn in enumerate(director_names):
        directors.append({
            "name": dn,
            "id_type": detect_id_type(dir_nric) if i == 0 else "NRIC",
            "id_no": dir_nric if i == 0 else "",
            "address": dir_addr if i == 0 else "",
            "nationality": dir_nat,
            "appointment_date": _clean_date(rec.get("Director_Appointment_Date")) or _clean_date(rec.get("Company_Reg_Date")),
        })
    if len(directors) > 1:
        notices.append("Multiple directors detected; only the first has ID/address from the sheet "
                       "(the sheet has single Director_NRIC/Address columns) - fill the rest manually.")

    # Share capital: not present in the sheet -> defaults or flags.
    total_shares = args.total_shares
    paid_amount = args.paid_up_amount
    notices.append(f"Share capital not in sheet - using {args.paid_up_currency} {paid_amount:,} "
                   f"paid-up / {total_shares:,} ordinary shares (override with --paid-up-amount/--total-shares).")

    # Shareholder: explicit column if present, else single-owner = first director.
    sh_name = _clean(rec.get("Shareholder_Name"))
    if sh_name:
        sh_id = _clean(rec.get("Shareholder_Pass_ID"))
        shareholders = [{
            "name": sh_name,
            "id_type": (_clean(rec.get("Shareholder_Pass_Type")) or detect_id_type(sh_id)).upper(),
            "id_no": sh_id,
            "address": _clean(rec.get("Shareholder_Address")),
            "shares": total_shares, "class": "ORDINARY",
        }]
    elif directors:
        d0 = directors[0]
        shareholders = [{
            "name": d0["name"], "id_type": d0["id_type"], "id_no": d0["id_no"],
            "address": d0["address"], "shares": total_shares, "class": "ORDINARY",
        }]
        notices.append("No Shareholder_Name in sheet - assuming single-owner company "
                       "(shareholder = first director).")
    else:
        shareholders = []

    # Controllers (RORC) are auto-detected by the generator from shareholders
    # holding >= 25% of the shares - no manual entry needed.
    controllers = []
    notices.append("RORC auto-detected at generation: shareholders holding >= 25% of shares.")

    # Nominee director.
    nom_req = str(rec.get("Nominee_Required")).strip().lower() in ("true", "1", "yes")
    nom_name = _clean(rec.get("Nominee_Director_Name"))
    if nom_req and nom_name:
        nominee = {"name": nom_name, "address": _clean(rec.get("Nominee_Director_Address")), "required": True}
    else:
        nominee = {"required": False}

    intake = {
        "company": {
            "name": name,
            "reg_date": _clean_date(rec.get("Company_Reg_Date")),
            "uen": _clean(rec.get("Company_UEN")),
            "registered_office": _clean(rec.get("Registered_Office_Address")) or DEFAULT_REG_OFFICE,
            "ssic_primary": _clean(rec.get("SSIC_Primary")),
            "ssic_primary_desc": _clean(rec.get("SSIC_Primary_Desc")),
            "ssic_secondary": _clean(rec.get("SSIC_Secondary")),
            "ssic_secondary_desc": _clean(rec.get("SSIC_Secondary_Desc")),
            "total_shares": total_shares,
            "paid_up_currency": args.paid_up_currency,
            "paid_up_amount": paid_amount,
            "preference_shares": "Nil",
            "fye_first": _clean(rec.get("First_FYE_Date")),
            "fye_ddmmm": _clean(rec.get("Financial_Year_End_DDMMM")),
        },
        "secretary": {"name": _clean(rec.get("Secretary_Name")) or "LOO YUN HAW, JONATHAN"},
        "directors": directors,
        "shareholders": shareholders,
        "controllers": controllers,
        "nominee_director": nominee,
    }
    return intake


def build_sp_intake(rec, args, notices):
    ssic_desc = _clean(rec.get("SSIC Description"))
    reg_addr = _clean(rec.get("Registered Business Address"))
    # Data-quality guard: SP sheet sometimes has the SSIC text pasted into the
    # address column, or the address is blank.
    if not reg_addr or reg_addr == ssic_desc:
        notices.append(f"Registered business address missing/invalid in sheet - "
                       f"falling back to default AW address ({DEFAULT_REG_OFFICE}).")
        reg_addr = DEFAULT_REG_OFFICE

    owner = {
        "name": _clean(rec.get("Owner Name")).upper(),
        "id_type": (_clean(rec.get("Identification type (NRIC/FIN)")) or detect_id_type(_clean(rec.get("Identification number")))).upper(),
        "id_no": _clean(rec.get("Identification number")),
        "nationality": _clean(rec.get("Owner Nationality")),
        "residential_address": _clean(rec.get("Owner Residential Address")),
        "contact_number": _clean(rec.get("Owner Contact Number")),
        "email": _clean(rec.get("Owner Email Address")),
    }
    for f in ("nationality", "residential_address", "contact_number", "email"):
        if not owner[f]:
            notices.append(f"Owner {f.replace('_', ' ')} is blank in the sheet - "
                           f"the document will show a gap; fill it in before sending.")

    intake = {
        "company_name": _clean(rec.get("Company Name")).upper(),
        "owner": owner,
        "ssic_number": _clean(rec.get("SSIC Number")),
        "ssic_description": ssic_desc,
        "registered_business_address": reg_addr,
        "reg_date": args.reg_date or "",
        "letter_date": args.letter_date or "",
    }
    return intake


# --------------------------------------------------------------------------- #
# validation
# --------------------------------------------------------------------------- #
def validate_pte(intake):
    errs, warns = [], []
    if not intake["company"]["name"]:
        errs.append("Company_Name is empty.")
    if not intake["directors"]:
        errs.append("No director found in the row.")
    if not intake["company"]["ssic_primary"]:
        warns.append("SSIC_Primary is empty - the business activity will be blank.")
    has_local = any(d.get("id_type", "").upper() in ("NRIC", "FIN") for d in intake["directors"])
    nominee = intake.get("nominee_director", {}).get("required")
    if not has_local and not nominee:
        warns.append("No Singapore-resident director (NRIC/FIN) and no nominee - "
                     "ACRA requires at least one local director. Add a nominee before lodging.")
    return errs, warns


def validate_sp(intake):
    errs, warns = [], []
    if not intake["company_name"]:
        errs.append("Company Name is empty.")
    if not intake["owner"]["name"]:
        errs.append("Owner Name is empty.")
    if not intake["owner"]["id_no"]:
        errs.append("Owner identification number is empty.")
    return errs, warns


# --------------------------------------------------------------------------- #
# main
# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(description="Generate an incorporation pack directly from the intake spreadsheet.")
    ap.add_argument("--entity", required=True, choices=["pte", "sp"])
    ap.add_argument("--sheet", default="", help="override the intake spreadsheet path")
    ap.add_argument("--company", default="", help="select record by company name")
    ap.add_argument("--row", type=int, default=None, help="select record by 1-based data row")
    ap.add_argument("--list", action="store_true", help="list records in the sheet and exit")
    ap.add_argument("--dry-run", action="store_true", help="print the intake JSON without generating")
    # Pte-only capital flags (sheet has no capital columns)
    ap.add_argument("--paid-up-amount", type=int, default=1000)
    ap.add_argument("--paid-up-currency", default="SGD")
    ap.add_argument("--total-shares", type=int, default=1000)
    # SP date flags
    ap.add_argument("--reg-date", default="", help="SP registration date (YYYY-MM-DD)")
    ap.add_argument("--letter-date", default="", help="SP engagement letter date (e.g. '19 July 2026')")
    # passthrough to the generators
    ap.add_argument("--output-root", default="")
    ap.add_argument("--output-dir", default="")
    ap.add_argument("--counter", default="")
    ap.add_argument("--pack-ref", default="")
    args = ap.parse_args()

    sheet = Path(args.sheet).resolve() if args.sheet else _default_sheet(args.entity)
    if not sheet.exists():
        sys.exit(f"ERROR: intake sheet not found: {sheet}")

    key_col = "Company_Name" if args.entity == "pte" else "Company Name"
    header, records = load_rows(sheet)

    if args.list:
        print(f"{args.entity.upper()} sheet: {sheet}")
        print(f"{'Row':>4}  {key_col}")
        for i, rec in enumerate(records, start=1):
            nm = _clean(rec.get(key_col))
            if nm:
                print(f"{i:>4}  {nm}")
        return 0

    rec = pick_record(records, key_col, args.company, args.row, args.entity)

    notices = []
    if args.entity == "pte":
        intake = build_pte_intake(rec, args, notices)
        errs, warns = validate_pte(intake)
    else:
        intake = build_sp_intake(rec, args, notices)
        errs, warns = validate_sp(intake)

    label = intake["company"]["name"] if args.entity == "pte" else intake["company_name"]
    print(f"Selected {args.entity.upper()} record: {label}\n")
    for n in notices:
        print(f"  [note] {n}")
    for w in warns:
        print(f"  [WARN] {w}")
    if errs:
        for e in errs:
            print(f"  [ERROR] {e}", file=sys.stderr)
        sys.exit("Aborting: fix the errors above and re-run.")

    if args.dry_run:
        print("\n--- intake JSON (dry run, not generated) ---")
        print(json.dumps(intake, indent=2, default=str))
        return 0

    # write intake to a temp file and dispatch to the generator
    tmp = Path(tempfile.mkdtemp()) / "intake.json"
    tmp.write_text(json.dumps(intake, indent=2, default=str))

    script = "generate_all.py" if args.entity == "pte" else "generate_sp.py"
    cmd = [sys.executable, str(HERE / script), "--intake", str(tmp)]
    for flag in ("output_root", "output_dir", "counter", "pack_ref"):
        val = getattr(args, flag)
        if val:
            cmd += [f"--{flag.replace('_', '-')}", val]

    print(f"\nDispatching to {script} ...\n")
    return subprocess.call(cmd)


if __name__ == "__main__":
    sys.exit(main())
