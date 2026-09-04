#!/usr/bin/env python3
"""
Assembly Works - Sole Proprietorship Document Generator (separate flow).

Produces the 2-document SP registration pack from a single JSON intake:
    A) Engagement Letter (Registered Office Address Services) - SP
    B) Sole Proprietorship Information Form

This is a SEPARATE flow from the Pte Ltd generator (generate_all.py). A sole
proprietorship has no directors, secretary, shares, resolutions, RORC or
nominee, so none of the Pte Ltd pack applies.

Both source templates carry leftover hardcoded values from the last manual
edit (company name, owner surname, previous owner's full name and residential
address). Like the Pte Ltd Form 45B handling, this script scrubs those
leftovers with targeted text replacements after the mail-merge pass.

Usage:
    python3 generate_sp.py --intake sp_client.json
                           [--output-root /path/Generated | --output-dir /path/out]
                           [--sp-template-dir /path/to/templates]
                           [--counter /path/counter.json]
                           [--config /path/config.json]
                           [--pack-ref AW-2026-0007]   # override for re-runs
"""
from __future__ import annotations
import argparse
import json
import re
import sys
from datetime import datetime, date
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from merge_engine import merge_docx, find_unresolved_placeholders  # noqa: E402

from docx import Document  # noqa: E402
from docx.shared import Pt, RGBColor  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402

GREY = RGBColor(0x59, 0x59, 0x59)

# ---- SP pack document specs ------------------------------------------------ #
# Template file names as copied into Templates/pack-sp/ (or the skill assets/).
SP_PACK = [
    {"id": "engagement", "file": "Engagement Letter - SP - r2.docx",
     "out": "01 - Engagement Letter ({c}).docx", "suffix": "A"},
    {"id": "spform", "file": "SP Incorporation Form r1.docx",
     "out": "02 - Sole Proprietorship Information Form ({c}).docx", "suffix": "B",
     "spform": True},
]

# ---- hardcoded leftovers baked into the current templates ------------------ #
# Engagement Letter: Company_Name / Owner_Name ARE merge fields; these are the
# cached field-result values kept as fallback text replacements in case a copy
# is plain text rather than a live field.
ENGAGEMENT_LEFTOVERS = {
    "company": "SAMPLE BUSINESS NAME",
    "owner": "SAMPLE OWNER NAME",
    "date": "4 August 2025",
}
# SP Information Form: these are NOT merge fields - plain hardcoded text.
SPFORM_LEFTOVERS = {
    "company": "SAMPLE BUSINESS NAME",
    "owner_full": "SAMPLE OWNER NAME",   # signature block, fully hardcoded
    "owner_surname": " OWNER NAME",           # dangling run after the Owner_Name field
    "residential_address": "1 TEMPLATE STREET, SINGAPORE 000000",
}


def sanitize(s: str) -> str:
    s = (s or "").strip()
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", s)
    s = re.sub(r"\s+", " ", s)
    return s.rstrip(". ")


def fmt_today() -> str:
    return date.today().strftime("%-d %B %Y")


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


def build_values(data):
    """Flatten the SP intake into the MERGEFIELD dict used by both templates."""
    owner = data.get("owner", {}) or {}
    return {
        # Engagement Letter fields
        "Company_Name": data.get("company_name", ""),
        "Owner_Name": owner.get("name", ""),
        # SP Information Form fields
        "Owner_Nationality": owner.get("nationality", ""),
        "Owner_Email_Address": owner.get("email", ""),
        "Owner_Contact_Number": str(owner.get("contact_number", "") or ""),
        "Identification_type_NRICFIN": (owner.get("id_type", "") or "").upper(),
        "Identification_number": owner.get("id_no", ""),
        "Registered_Business_Address": data.get("registered_business_address", ""),
        "SSIC_Number": str(data.get("ssic_number", "") or ""),
        "SSIC_Description": data.get("ssic_description", ""),
    }


def engagement_replacements(company, owner_name, letter_date):
    """Fallback text replacements + live date for the SP engagement letter."""
    reps = {}
    if ENGAGEMENT_LEFTOVERS["date"] != letter_date:
        reps[ENGAGEMENT_LEFTOVERS["date"]] = letter_date
    if company and ENGAGEMENT_LEFTOVERS["company"] != company:
        reps[ENGAGEMENT_LEFTOVERS["company"]] = company
    if owner_name and ENGAGEMENT_LEFTOVERS["owner"] != owner_name:
        reps[ENGAGEMENT_LEFTOVERS["owner"]] = owner_name
    return reps or None


def spform_replacements(company, owner_name, residential):
    """Scrub the hardcoded leftovers in the SP Information Form.
    Order matters: replace the full previous-owner name BEFORE stripping the
    dangling ' OWNER NAME' surname, so the two don't interfere."""
    reps = {}
    if owner_name:
        reps[SPFORM_LEFTOVERS["owner_full"]] = owner_name          # 1) signature name
    if company:
        reps[SPFORM_LEFTOVERS["company"]] = company                # 2) hardcoded company
    reps[SPFORM_LEFTOVERS["residential_address"]] = residential or "______________________"  # 3)
    reps[SPFORM_LEFTOVERS["owner_surname"]] = ""                   # 4) strip dangling surname
    return reps


def _first_existing(*paths):
    for p in paths:
        if p and Path(p).exists():
            return Path(p).resolve()
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--intake", required=True)
    ap.add_argument("--config", default=str(HERE / "config.json"),
                    help="optional; provides sp_template_dir / output_root defaults")
    ap.add_argument("--counter", default=str(HERE / "counter.json"))
    ap.add_argument("--sp-template-dir", default="",
                    help="folder holding the two SP templates (overrides config)")
    ap.add_argument("--output-dir", default="",
                    help="exact output folder (skips the auto <ref> - <company> naming)")
    ap.add_argument("--output-root", default="",
                    help="parent folder; a <ref> - <company> subfolder is created inside")
    ap.add_argument("--pack-ref", default="", help="override auto ref (for re-runs)")
    args = ap.parse_args()

    # Config is optional. When present it supplies default template/output dirs.
    cfg = {}
    cfg_dir = HERE
    cfg_path = Path(args.config)
    if cfg_path.exists():
        cfg = json.loads(cfg_path.read_text())
        cfg_dir = cfg_path.resolve().parent

    def _resolve(p):
        pp = Path(p)
        return pp if pp.is_absolute() else (cfg_dir / pp).resolve()

    # Template dir: explicit arg > config > assets/ (packaged skill) > working-folder default.
    if args.sp_template_dir:
        sp_dir = Path(args.sp_template_dir).resolve()
    elif cfg.get("sp_template_dir"):
        sp_dir = _resolve(cfg["sp_template_dir"])
    else:
        sp_dir = _first_existing(HERE.parent / "assets", cfg_dir / "../Templates/pack-sp") \
                 or (cfg_dir / "../Templates/pack-sp").resolve()

    if args.output_dir:
        output_root = None
    elif args.output_root:
        output_root = Path(args.output_root).resolve()
    elif cfg.get("output_root"):
        output_root = _resolve(cfg["output_root"])
    else:
        output_root = (cfg_dir / "../Generated").resolve()

    data = json.loads(Path(args.intake).read_text())
    company = (data.get("company_name") or "").strip()
    if not company:
        print("ERROR: company_name is required", file=sys.stderr)
        return 1

    owner = data.get("owner", {}) or {}
    owner_name = (owner.get("name") or "").strip()
    residential = (owner.get("residential_address") or "").strip()

    letter_date = (data.get("letter_date") or "").strip() or fmt_today()
    reg_date = parse_date(data.get("reg_date"))
    year = reg_date.year if reg_date else datetime.now().year

    if args.pack_ref:
        pack_ref = args.pack_ref
    else:
        pack_ref, _ = next_pack_ref(Path(args.counter), year)

    if args.output_dir:
        out_dir = Path(args.output_dir).resolve()
    else:
        out_dir = output_root / f"{pack_ref} - {sanitize(company)}"
    out_dir.mkdir(parents=True, exist_ok=True)

    values = build_values(data)
    eng_reps = engagement_replacements(company, owner_name, letter_date)
    form_reps = spform_replacements(company, owner_name, residential)

    manifest = []
    n_ok = 0
    n_fail = 0
    safe_company = sanitize(company)
    print(f"Generating SP pack {pack_ref} for {company}")
    print(f"  Output: {out_dir}\n")

    for spec in SP_PACK:
        tpath = sp_dir / spec["file"]
        if not tpath.exists():
            print(f"  [ERR] template missing: {spec['file']}", file=sys.stderr)
            n_fail += 1
            continue
        reps = form_reps if spec.get("spform") else eng_reps
        name = spec["out"].format(c=safe_company)
        op = out_dir / name
        try:
            merge_docx(tpath, op, values, text_replacements=reps)
            stamp_footer(op, f"Pack Ref: {pack_ref}-{spec['suffix']}")
            print(f"  [OK]  {name}")
            manifest.append({"ref": f"{pack_ref}-{spec['suffix']}", "name": name})
            n_ok += 1
        except Exception as e:
            print(f"  [ERR] {name}: {e}", file=sys.stderr)
            n_fail += 1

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

    summary = {
        "entity_type": "sole_proprietorship",
        "pack_ref": pack_ref, "company": company, "owner": owner_name,
        "output_dir": str(out_dir), "ok": n_ok, "failed": n_fail,
        "manifest": manifest,
        "unresolved_placeholders": placeholder_hits,
    }
    print(f"\nSummary: {n_ok} ok, {n_fail} failed.")
    print("RESULT_JSON:", json.dumps(summary))
    return 0 if n_fail == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
