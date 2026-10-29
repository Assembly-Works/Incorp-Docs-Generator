#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Open the registers for a company that ALREADY EXISTS.

    python open_existing_company.py <ACRA Register of Members.pdf> [--outdir DIR]

Writes, into DIR (default: the company's name):

    Company Registers (RORC ROND RONS) - <COMPANY>.xlsx
    Register of Share Certificates - <COMPANY>.xlsx
    OPENING NOTES - <COMPANY>.txt

and then the certificates come from make_share_certificates.py against the
second file, exactly as they would for a new incorporation.

WHAT THIS ASSERTS, AND WHAT IT LEAVES BLANK
-------------------------------------------
The ACRA Register of Members is the only authoritative source we can pull
without the client's own file.  It carries members, their current holding per
class, dates entered and ceased, address, ID, nationality and a "shares held
in trust" Y/N flag.  It does NOT carry share certificate numbers, the
certificate chain, directors, dates of birth, nominator particulars, or
buy-backs and reductions.

So:

  * Certificate numbers are ASSIGNED ON OPENING — 001, 002, … in the order
    the ROM lists members, one per class held.  That is a defensible opening
    for a company that never issued certificates.  It is an assumption, and
    every row says so in its own Details column.  If the company HAS issued
    certificates, do not use this; key the real numbers in instead.
  * RORC is written on the >=25% SHAREHOLDING LIMB ONLY.  Voting power, the
    right to appoint or remove a majority of directors, and significant
    influence or control are not derivable from a share register and are not
    tested here.  Each row says which limb it was tested on.
  * ROND comes out EMPTY, always.  Directors are a different register and the
    ROM has none.  An empty ROND here is "not yet established", not a nil
    return that somebody checked.
  * RONS is written from the trust flag only, with the nominator blank.
  * Nothing is invented.  A member who ceased with no transfer out is flagged,
    not explained — that is what a buy-back or a reduction looks like in a ROM.

Reads the PDF through rom_to_book.py's parser (proven) and the column shapes
through register_templates.py, so neither can drift from the other.
"""
import argparse
import datetime
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import rom_to_book as ROM
import register_templates as T

from openpyxl import load_workbook
from openpyxl.styles import Alignment

TODAY = datetime.date.today()


def today_str():
    return "%d %s %d" % (TODAY.day, TODAY.strftime("%B"), TODAY.year)


def is_corporate(member):
    return "INDIVIDUAL" not in (member.get("type") or "").upper()


def money(n):
    return "{:,}".format(n)


def safe(name):
    return re.sub(r'[\\/:*?"<>|]', "", name).strip() or "Company"


# --------------------------------------------------------------- register rows
def register_row(kind, member, co, extra_remark=""):
    """One row on the firm's 19-column shape. Same shape for RORC/ROND/RONS."""
    corp = is_corporate(member)
    provenance = ("Opened from the ACRA Register of Members as at %s (authentication no. %s)."
                  % (co.get("as_at") or "—", co.get("auth") or "—"))
    remarks = provenance + (" " + extra_remark if extra_remark else "")
    return [
        "C" if corp else "I",                      # Individual (I) / Corporate (C)
        member.get("name", ""),                    # Full name or entity name
        member.get("address", ""),                 # Residential address / registered office
        "" if corp else member.get("idno", ""),    # ID card or passport no.
        member.get("nationality", ""),             # Nationality
        "",                                        # Date of Birth — not in the ROM
        "",                                        # Aliases — not in the ROM
        member.get("idno", "") if corp else "",    # UEN
        "",                                        # Legal form — not in the ROM
        "",                                        # Jurisdiction — not in the ROM
        "",                                        # Statute — not in the ROM
        "",                                        # Corporate entity register of members
        member.get("entered", ""),                 # Date of becoming
        member.get("ceased", ""),                  # Date of cessation
        today_str(),                               # Date of Entry/Update
        "",                                        # Changes (if applicable)
        "",                                        # Notice Sent
        "",                                        # Confirmation Received
        remarks,                                   # Remarks
    ]


LIMB_NOTE = ("Tested on the 25%-or-more shareholding limb only. Voting power, the right to "
             "appoint or remove a majority of directors, and significant influence or control "
             "have not been assessed — confirm with the client.")
TRUST_NOTE = ("ACRA ROM records these shares as held in trust. Nominator name, address and "
              "nationality are not in the ROM — obtain them from the client before filing.")


def write_rows(ws, rows, start=2):
    for i, row in enumerate(rows):
        for j, v in enumerate(row, start=1):
            c = ws.cell(row=start + i, column=j, value=v)
            c.alignment = Alignment(vertical="top", wrap_text=True)


# ------------------------------------------------------------------- the build
def open_company(rom_pdf, outdir=None):
    text = ROM.pdftext(rom_pdf)
    co, members = ROM.parse(text)
    if not co.get("name"):
        sys.exit("Could not read a company name out of that PDF — is it an ACRA "
                 "Register of Members?")
    company = co["name"]
    outdir = outdir or safe(company)
    os.makedirs(outdir, exist_ok=True)

    notes = []
    live_total = sum(h["shares"] for m in members for h in m["holdings"])

    # ---- Register of Share Certificates ----------------------------------
    reg_rows, ctrl_rows, ns_rows = [], [], []
    cert = 0
    folio = 0
    for m in members:
        folio += 1
        holdings = m["holdings"] or [{"class": "ORDINARY", "shares": 0, "trust": "N"}]
        for h in holdings:
            cert += 1
            ceased = bool(m.get("ceased"))
            shares = h["shares"]
            acquired = sum(int(a["acquired"].replace(",", ""))
                           for a in m.get("acquired", []) if a.get("acquired"))
            out_rows = [a for a in m.get("acquired", []) if a.get("out")]
            if ceased or shares == 0:
                status = "Surrendered"
                shown = acquired or shares
                detail = ("Ceased to be a member on %s per the ACRA Register of Members as at "
                          "%s. Mechanism not shown in the ROM — to be confirmed."
                          % (m.get("ceased") or "—", co.get("as_at") or "—")) if ceased else \
                         ("No shares held as at %s per the ACRA Register of Members."
                          % (co.get("as_at") or "—"))
                if ceased and not out_rows and acquired:
                    notes.append(
                        "%s ceased to be a member on %s holding %s, but the ROM shows no transfer "
                        "out for the %s shares acquired on %s. The ROM lists only incorporation, "
                        "amalgamation, allotment and transfer lodgements, so a buy-back or a "
                        "capital reduction would not appear. Confirm the mechanism from the "
                        "company's own records before relying on this row."
                        % (m["name"], m.get("ceased"), money(shares), money(acquired),
                           (m.get("acquired") or [{}])[0].get("date", "—")))
            else:
                status = "Active"
                shown = shares
                detail = ("Certificate number assigned on opening the register from the ACRA "
                          "Register of Members as at %s — not a number the company issued."
                          % (co.get("as_at") or "—"))
            reg_rows.append([
                "%03d" % cert, h["class"], shown, company, co.get("uen", ""),
                m["name"], ROM.id_label(m.get("idtype")), m.get("idno", ""),
                m.get("address", ""), folio, m.get("entered", ""), status, detail, "", "",
            ])
            if h.get("trust") == "Y":
                ns_rows.append(register_row("ns", m, co, TRUST_NOTE))

        # ---- RORC, shareholding limb only --------------------------------
        held = sum(x["shares"] for x in m["holdings"])
        pct = (held / live_total) if live_total else 0
        acquired = sum(int(a["acquired"].replace(",", ""))
                       for a in m.get("acquired", []) if a.get("acquired"))
        if pct >= 0.25 or (m.get("ceased") and acquired):
            extra = LIMB_NOTE
            if held and live_total:
                extra = ("Holds %s of %s shares (%.2f%%). " % (money(held), money(live_total),
                                                              pct * 100)) + LIMB_NOTE
            ctrl_rows.append(register_row("rorc", m, co, extra))

    # ---- write the two workbooks -----------------------------------------
    regs_path = os.path.join(
        outdir, "Company Registers (RORC ROND RONS) - %s.xlsx" % safe(company))
    rsc_path = os.path.join(
        outdir, "Register of Share Certificates - %s.xlsx" % safe(company))
    T.build_registers(regs_path)
    T.build_share_register(rsc_path)

    wb = load_workbook(regs_path)
    write_rows(wb["RORC"], ctrl_rows)
    write_rows(wb["RONS"], ns_rows)
    wb.save(regs_path)

    wb = load_workbook(rsc_path)
    ws = wb["REGISTER"]
    write_rows(ws, reg_rows)
    for i in range(len(reg_rows)):
        ws.cell(row=2 + i, column=1).number_format = "@"
        ws.cell(row=2 + i, column=3).number_format = "#,##0"
    wb.save(rsc_path)

    # ---- opening notes ----------------------------------------------------
    notes_path = os.path.join(outdir, "OPENING NOTES - %s.txt" % safe(company))
    with open(notes_path, "w", encoding="utf-8") as f:
        w = f.write
        w("REGISTERS OPENED FROM THE ACRA REGISTER OF MEMBERS\n")
        w("=" * 66 + "\n\n")
        w("Company        : %s (%s)\n" % (company, co.get("uen", "")))
        w("ROM as at      : %s\n" % (co.get("as_at") or "—"))
        w("Authentication : %s\n" % (co.get("auth") or "—"))
        w("Opened on      : %s\n" % today_str())
        w("Members read   : %d\n" % len(members))
        w("Register rows  : %d   RORC rows: %d   RONS rows: %d   ROND rows: 0\n\n"
          % (len(reg_rows), len(ctrl_rows), len(ns_rows)))

        w("STATUS: INCOMPLETE. Do not file until the items below are answered.\n\n")

        w("MUST BE OBTAINED FROM THE CLIENT OR THE COMPANY'S OWN FILE\n")
        w("-" * 66 + "\n")
        w(" 1. Dates of birth for every individual controller (not in the ROM).\n")
        w(" 2. For every corporate controller: legal form, jurisdiction, the statute it is\n"
          "    registered under, and the name of that jurisdiction's register.\n")
        w(" 3. The three RORC limbs this cannot test — voting power, the right to appoint or\n"
          "    remove a majority of directors, and significant influence or control.\n")
        w(" 4. Whether any director is a nominee, and if so for whom and from what date.\n"
          "    ROND is EMPTY because the ROM has no directors — that is 'not established',\n"
          "    not a nil return.\n")
        if ns_rows:
            w(" 5. Nominator particulars for the %d shareholding(s) the ROM flags as held in\n"
              "    trust.\n" % len(ns_rows))
        else:
            w(" 5. Whether any shareholder holds for someone else. The ROM's trust flag is N\n"
              "    throughout, which is what the company told ACRA, not an independent check.\n")
        w(" 6. Any share certificates the company has ALREADY issued. Certificate numbers\n"
          "    below were assigned on opening, in ROM order. If real certificates exist,\n"
          "    replace these numbers with the real ones before printing anything.\n\n")

        if notes:
            w("FLAGS RAISED BY THE ROM ITSELF\n")
            w("-" * 66 + "\n")
            for i, n in enumerate(notes, 1):
                w(" %d. %s\n\n" % (i, n))

        w("CERTIFICATE ROWS AS OPENED\n")
        w("-" * 66 + "\n")
        for r in reg_rows:
            w("  %s  %-11s %14s  %-30s %s\n"
              % (r[0], r[1], money(r[2]) if isinstance(r[2], int) else r[2],
                 r[5][:30], r[11]))
        w("\nNext: fill the gaps above, then run\n")
        w('  python make_share_certificates.py "%s"\n' % os.path.basename(rsc_path))

    return regs_path, rsc_path, notes_path, co, members, reg_rows, ctrl_rows, ns_rows, notes


def main():
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("rom_pdf", help="ACRA Register of Members, as a PDF")
    p.add_argument("--outdir")
    a = p.parse_args()
    regs, rsc, notes_path, co, members, reg, ctrl, ns, flags = open_company(a.rom_pdf, a.outdir)
    print("COMPANY :", co.get("name"), co.get("uen"), "| ROM as at", co.get("as_at"))
    print("MEMBERS :", len(members))
    print("WROTE   :", regs)
    print("         ", rsc)
    print("         ", notes_path)
    print("ROWS    : register %d | RORC %d | RONS %d | ROND 0 (the ROM has no directors)"
          % (len(reg), len(ctrl), len(ns)))
    for f in flags:
        print("\n!! FLAG:", f)
    print("\nREAD THE OPENING NOTES BEFORE FILING ANYTHING.")


if __name__ == "__main__":
    main()
