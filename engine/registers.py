#!/usr/bin/env python3
"""
Statutory register generator for Assembly Works incorporations.

Builds three ACRA-compliant maintained registers as .docx files:

  * Register of Registrable Controllers (RORC)  -- Companies Act s.386AF
  * Register of Nominee Directors (ROND)         -- Companies Act s.386AO
  * Register of Nominee Shareholders (RONS)      -- Companies Act s.386AS

These are the *standing registers the company keeps*, not the s.386AG/AM
notices (those are produced separately by the document pack). The registers
are tabular and may contain one or more entries, so they are built
programmatically rather than by mail-merge.

All three are stamped with the pack reference number so every page ties back
to the same incorporation pack.
"""
from __future__ import annotations
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

NAVY = RGBColor(0x1F, 0x33, 0x55)
GREY = RGBColor(0x59, 0x59, 0x59)
BLANK = "—"


def _set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trPr.append(th)


def _base_document():
    doc = Document()
    # python-docx's default settings.xml uses <w:zoom w:val="bestFit"/>, which the
    # strict OOXML schema rejects because w:percent is required. Add a valid percent.
    from docx.oxml.ns import qn as _qn
    _zoom = doc.settings.element.find(_qn("w:zoom"))
    if _zoom is not None:
        _zoom.set(_qn("w:percent"), "100")
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)
    for section in doc.sections:
        section.top_margin = Cm(1.8)
        section.bottom_margin = Cm(1.8)
        section.left_margin = Cm(1.8)
        section.right_margin = Cm(1.8)
        section.orientation = 1  # landscape set below where needed
    return doc


def _landscape(doc):
    from docx.enum.section import WD_ORIENT
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    new_w, new_h = sec.page_height, sec.page_width
    sec.page_width = new_w
    sec.page_height = new_h


def _heading_block(doc, title, company, uen, pack_ref):
    firm = doc.add_paragraph()
    firm.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = firm.add_run("ASSEMBLY WORKS")
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = NAVY

    h = doc.add_paragraph()
    rh = h.add_run(title)
    rh.bold = True
    rh.font.size = Pt(15)
    rh.font.color.rgb = NAVY

    meta = doc.add_paragraph()
    meta.add_run("Company: ").bold = True
    meta.add_run(company or BLANK)
    meta.add_run("    |    UEN: ").bold = True
    meta.add_run(uen or "(pending incorporation)")
    meta.add_run("    |    Pack Ref: ").bold = True
    rr = meta.add_run(pack_ref or BLANK)
    rr.font.color.rgb = GREY
    for run in meta.runs:
        run.font.size = Pt(9)

    note = doc.add_paragraph()
    nr = note.add_run(
        "This register is maintained by the company pursuant to the Companies Act 1967. "
        "Particulars must be updated within the statutory timeframe of any change."
    )
    nr.italic = True
    nr.font.size = Pt(8)
    nr.font.color.rgb = GREY
    doc.add_paragraph()


def _add_table(doc, headers, rows, widths_cm=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    hdr = table.rows[0]
    _set_repeat_header(hdr)
    for i, htext in enumerate(headers):
        cell = hdr.cells[i]
        _set_cell_bg(cell, "1F3355")
        p = cell.paragraphs[0]
        run = p.add_run(htext)
        run.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.size = Pt(8.5)
    for rowdata in rows:
        cells = table.add_row().cells
        for i, val in enumerate(rowdata):
            p = cells[i].paragraphs[0]
            run = p.add_run("" if val is None else str(val))
            run.font.size = Pt(8.5)
    if widths_cm:
        for col_idx, w in enumerate(widths_cm):
            for row in table.rows:
                row.cells[col_idx].width = Cm(w)
    return table


def _footer(doc, pack_ref, doc_ref_suffix):
    # Write the reference into the actual page footer (every page), not the body.
    sec = doc.sections[0]
    footer = sec.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(f"Ref: {pack_ref}-{doc_ref_suffix}   |   Maintained by Assembly Works on behalf of the company.")
    r.italic = True
    r.font.size = Pt(8)
    r.font.color.rgb = GREY


# --------------------------------------------------------------------------- #
# RORC — Register of Registrable Controllers
# --------------------------------------------------------------------------- #
def build_rorc(data, out_path, pack_ref):
    company = data["company"]["name"]
    uen = data["company"].get("uen", "")
    controllers = data.get("controllers", [])

    doc = _base_document()
    _landscape(doc)
    _heading_block(doc, "REGISTER OF REGISTRABLE CONTROLLERS", company, uen, pack_ref)

    headers = [
        "No.", "Full name", "Type", "Aliases",
        "Residential / Registered office address", "Nationality / Jurisdiction",
        "ID / UEN no.", "Date of birth", "Date became controller", "Date ceased",
    ]
    rows = []
    for idx, c in enumerate(controllers, start=1):
        is_corp = (c.get("type", "Individual").lower().startswith("corp"))
        rows.append([
            idx,
            c.get("name", ""),
            "Corporate" if is_corp else "Individual",
            c.get("aliases", "") or BLANK,
            c.get("address", ""),
            c.get("nationality", "") or BLANK,
            c.get("id_no", ""),
            (BLANK if is_corp else (c.get("dob", "") or BLANK)),
            c.get("date_became", "") or BLANK,
            c.get("date_ceased", "") or BLANK,
        ])
    if not rows:
        rows.append([1] + [BLANK] * (len(headers) - 1))
    _add_table(doc, headers, rows,
               widths_cm=[1.0, 4.0, 2.0, 2.5, 5.5, 2.8, 2.8, 2.2, 2.8, 2.2])

    doc.add_paragraph()
    note = doc.add_paragraph()
    nr = note.add_run(
        "A registrable controller is an individual or legal entity that holds, directly or indirectly, "
        "more than 25% of the shares or voting rights in the company, or otherwise exercises significant "
        "control over the company."
    )
    nr.italic = True
    nr.font.size = Pt(8)
    nr.font.color.rgb = GREY
    _footer(doc, pack_ref, "RORC")
    doc.save(out_path)
    return out_path


# --------------------------------------------------------------------------- #
# ROND — Register of Nominee Directors
# --------------------------------------------------------------------------- #
def build_rond(data, out_path, pack_ref):
    company = data["company"]["name"]
    uen = data["company"].get("uen", "")
    nd = data.get("nominee_director") or {}

    doc = _base_document()
    _landscape(doc)
    _heading_block(doc, "REGISTER OF NOMINEE DIRECTORS", company, uen, pack_ref)

    headers = [
        "No.", "Nominee director name", "ID / passport no.",
        "Nominator name", "Nominator address",
        "Nominator nationality / jurisdiction",
        "Date became nominee", "Date ceased",
    ]
    rows = []
    if nd.get("name"):
        rows.append([
            1,
            nd.get("name", ""),
            nd.get("id_no", ""),
            nd.get("nominator", "") or BLANK,
            nd.get("nominator_address", "") or BLANK,
            nd.get("nominator_nationality", "") or BLANK,
            nd.get("date_became", "") or BLANK,
            nd.get("date_ceased", "") or BLANK,
        ])
    else:
        rows.append([1] + [BLANK] * (len(headers) - 1))
    _add_table(doc, headers, rows,
               widths_cm=[1.0, 4.5, 3.2, 4.0, 5.5, 3.2, 2.8, 2.2])

    doc.add_paragraph()
    note = doc.add_paragraph()
    nr = note.add_run(
        "A nominee director is a director who is accustomed or under an obligation to act in accordance "
        "with the directions, instructions or wishes of another person. This register records the nominee "
        "director and the particulars of the nominator."
    )
    nr.italic = True
    nr.font.size = Pt(8)
    nr.font.color.rgb = GREY
    _footer(doc, pack_ref, "ROND")
    doc.save(out_path)
    return out_path


# --------------------------------------------------------------------------- #
# RONS — Register of Nominee Shareholders
# --------------------------------------------------------------------------- #
def build_rons(data, out_path, pack_ref):
    company = data["company"]["name"]
    uen = data["company"].get("uen", "")
    ns = data.get("nominee_shareholder") or {}

    doc = _base_document()
    _landscape(doc)
    _heading_block(doc, "REGISTER OF NOMINEE SHAREHOLDERS", company, uen, pack_ref)

    headers = [
        "No.", "Nominee shareholder name", "ID / UEN no.",
        "No. of shares held", "Class",
        "Nominator name", "Nominator address",
        "Date became nominee", "Date ceased",
    ]
    rows = []
    if ns.get("name"):
        rows.append([
            1,
            ns.get("name", ""),
            ns.get("id_no", ""),
            ns.get("shares", "") or BLANK,
            ns.get("class", "ORDINARY"),
            ns.get("nominator", "") or BLANK,
            ns.get("nominator_address", "") or BLANK,
            ns.get("date_became", "") or BLANK,
            ns.get("date_ceased", "") or BLANK,
        ])
    else:
        rows.append([1] + [BLANK] * (len(headers) - 1))
    _add_table(doc, headers, rows,
               widths_cm=[1.0, 4.5, 3.0, 2.6, 2.0, 4.0, 5.5, 2.8, 2.2])

    doc.add_paragraph()
    note = doc.add_paragraph()
    nr = note.add_run(
        "A nominee shareholder holds shares in the company on behalf of another person (the nominator). "
        "This register records the nominee shareholder and the particulars of the nominator."
    )
    nr.italic = True
    nr.font.size = Pt(8)
    nr.font.color.rgb = GREY
    _footer(doc, pack_ref, "RONS")
    doc.save(out_path)
    return out_path
