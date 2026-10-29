#!/usr/bin/env python3
"""
Generate share certificates from the Register of Share Certificates.

    python make_share_certificates.py <register.xlsx> [options]

Every certificate is one row of the REGISTER sheet rendered through
"Share Certificate Template Data.docx", so the register and the certificates
cannot drift.  Output is a single .docx with one certificate per page,
keeping the template's page border, landscape setup and two-column
signature block.

Options
  --template PATH   the certificate .docx        (default: ./Share Certificate Template Data.docx)
  --out PATH        output file                  (default: "Share Certificates (<company>).docx")
  --certs 001,004   only these certificate numbers
  --all             include every row, not just Active ones
  --list            print the register and exit, printing nothing

By default only rows with Status = Active are printed: a surrendered
certificate has been given up and reprinting it is how two live
certificates for the same shares end up in a file.
"""
import argparse
import copy
import html
import os
import re
import shutil
import sys
import zipfile
from datetime import date, datetime

from openpyxl import load_workbook

# Register column -> «merge field» in the certificate template.
FIELD_MAP = {
    "Certificate No.": "Certificate_No",
    "Class": "Class",
    "No. of Shares": "No_of_Shares",
    "Company Name": "Company_Name",
    "Company UEN": "Company_UEN",
    "Share Issued to": "Share_Issued_to",
    "Identification type": "Identification_type",
    "Identification Number": "Identification_Number",
    "Address": "Address",
}

PAGE_BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'

RE_FLDSIMPLE = re.compile(r"<w:fldSimple\b[^>]*>(.*?)</w:fldSimple>", re.S)
RE_RUN_FLDCHAR = re.compile(
    r"<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:fldChar\b[^>]*/>(?:(?!</w:r>).)*?</w:r>", re.S
)
RE_RUN_INSTR = re.compile(
    r"<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:instrText\b[^>]*>.*?</w:instrText>"
    r"(?:(?!</w:r>).)*?</w:r>",
    re.S,
)
RE_PARA_IDS = re.compile(r'\s+w14:(?:paraId|textId)="[0-9A-Fa-f]+"')


def norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def read_register(path):
    wb = load_workbook(path, data_only=True)
    if "REGISTER" not in wb.sheetnames:
        sys.exit(f"{os.path.basename(path)} has no REGISTER sheet.")
    ws = wb["REGISTER"]
    headers = [c.value for c in ws[1]]
    idx = {norm(h): i for i, h in enumerate(headers) if h}
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not any(v not in (None, "") for v in r):
            continue
        rec = {}
        for h, i in idx.items():
            rec[h] = r[i] if i < len(r) else None
        rows.append(rec)
    return headers, rows


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%-d %B %Y") if os.name != "nt" else v.strftime("%#d %B %Y")
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, int):
        return f"{v:,}"
    return str(v).strip()


def values_for(rec):
    """Map one register row onto the template's merge field names."""
    out = {}
    for col, field in FIELD_MAP.items():
        out[field] = fmt(rec.get(norm(col)))
    # Certificate numbers are three digits from 001, and never renumbered.
    cn = out["Certificate_No"].replace(",", "")
    if cn.isdigit():
        out["Certificate_No"] = cn.zfill(3)
    return out


def flatten_fields(xml):
    """Turn MERGEFIELDs into plain text so the values survive a field update."""
    xml = RE_FLDSIMPLE.sub(lambda m: m.group(1), xml)
    xml = RE_RUN_FLDCHAR.sub("", xml)
    xml = RE_RUN_INSTR.sub("", xml)
    return xml


def fill(content, values, copy_no):
    xml = content
    for field, value in values.items():
        xml = xml.replace(f"«{field}»", html.escape(value))
    # anything the register did not supply prints blank, never as «Field»
    xml = re.sub(r"«[A-Za-z0-9_]+»", "", xml)
    # ids must be unique across the combined document
    xml = RE_PARA_IDS.sub("", xml)
    xml = re.sub(r'(<wp:docPr\s+id=")\d+(")', rf"\g<1>{1000 + copy_no}\g<2>", xml)
    xml = re.sub(r'(<w:bookmark(?:Start|End)[^>]*w:id=")\d+(")',
                 rf"\g<1>{1000 + copy_no}\g<2>", xml)
    return xml


def build(template, rows, out_path):
    with zipfile.ZipFile(template) as z:
        doc = z.read("word/document.xml").decode("utf-8")
        names = z.namelist()

    body_start = doc.index("<w:body>") + len("<w:body>")
    # the final sectPr is a direct child of body and governs the whole document
    last_sect = doc.rindex("<w:sectPr")
    tail = doc[last_sect:]
    content = flatten_fields(doc[body_start:last_sect])
    head = doc[:body_start]

    parts = []
    for i, rec in enumerate(rows):
        if i:
            parts.append(PAGE_BREAK)
        parts.append(fill(content, values_for(rec), i))
    new_doc = head + "".join(parts) + tail

    shutil.copyfile(template, out_path)
    # rewrite document.xml inside the copy, leaving every other part alone
    tmp = out_path + ".tmp"
    with zipfile.ZipFile(template) as zin, zipfile.ZipFile(
        tmp, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data = new_doc.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, out_path)
    return out_path


def main():
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("register")
    p.add_argument("--template", default="Share Certificate Template Data.docx")
    p.add_argument("--out")
    p.add_argument("--certs")
    p.add_argument("--all", action="store_true")
    p.add_argument("--list", action="store_true")
    a = p.parse_args()

    headers, rows = read_register(a.register)
    if not rows:
        sys.exit("The REGISTER sheet has no rows yet.")

    if a.list:
        for r in rows:
            print(f"{fmt(r.get('certificate no.')):>6}  "
                  f"{fmt(r.get('status')):<18}  "
                  f"{fmt(r.get('no. of shares')):>12}  "
                  f"{fmt(r.get('class')):<12}  "
                  f"{fmt(r.get('share issued to'))}")
        return

    chosen = rows
    if a.certs:
        want = {c.strip().lstrip("0") or "0" for c in a.certs.split(",")}
        chosen = [r for r in rows
                  if str(fmt(r.get("certificate no."))).lstrip("0") in want]
        if not chosen:
            sys.exit(f"No certificate matched {a.certs}.")
    elif not a.all:
        chosen = [r for r in rows if norm(r.get("status")) == "active"]
        if not chosen:
            sys.exit("No Active certificates. Use --all to print every row.")

    missing = [fmt(r.get("certificate no.")) for r in chosen
               if not fmt(r.get("company uen"))]
    if missing:
        print(f"Warning: no Company UEN on certificate(s) {', '.join(missing)} — "
              f"the certificate will print with that line blank.", file=sys.stderr)

    company = fmt(chosen[0].get("company name")) or "Company"
    safe = re.sub(r'[\\/:*?"<>|]', "", company)
    out = a.out or "Share Certificates ({}).docx".format(safe)
    build(a.template, chosen, out)
    print(f"{len(chosen)} certificate(s) -> {out}")


if __name__ == "__main__":
    main()
