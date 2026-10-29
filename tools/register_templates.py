#!/usr/bin/env python3
"""
The shapes of the two register workbooks, in one place.

Import from here rather than re-typing a header list: the firm files the
19-column register, the certificate register is Joey's 15 columns, and a
second copy of either is how the two drift apart.

Run directly to write the blank templates:

  1. Company Registers (RORC ROND RONS) - TEMPLATE.xlsx
     Three sheets, RORC / ROND / RONS, all on the firm's 19-column
     Register Template shape.

  2. Register of Share Certificates - TEMPLATE.xlsx
     REGISTER (15 columns, exactly the wording in the generator's
     RSC_HEADERS) + STATUS (the five statuses and their definitions).

Both are blank: header row, styling, widths, freeze pane, autofilter and
dropdowns.  Data starts on row 2.
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = os.path.expanduser("~/out")
os.makedirs(OUT, exist_ok=True)

NAVY = "1F3864"
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
HEAD_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Calibri", size=10)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
BODY_ALIGN = Alignment(vertical="top", wrap_text=True)


def style_header(ws, headers, widths, rows_to_prime=40):
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=i, value=h)
        c.fill, c.font, c.alignment, c.border = HEAD_FILL, HEAD_FONT, HEAD_ALIGN, BORDER
        ws.column_dimensions[get_column_letter(i)].width = widths[i - 1]
    ws.row_dimensions[1].height = 46
    # prime some empty rows so typed entries pick up the format
    for r in range(2, 2 + rows_to_prime):
        for i in range(1, len(headers) + 1):
            c = ws.cell(row=r, column=i)
            c.font, c.alignment, c.border = BODY_FONT, BODY_ALIGN, BORDER
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"


def add_list_validation(ws, col_letter, options, prompt, last_row=500):
    dv = DataValidation(
        type="list",
        formula1='"' + ",".join(options) + '"',
        allow_blank=True,
        showDropDown=False,
    )
    dv.prompt = prompt
    dv.promptTitle = "Pick one"
    ws.add_data_validation(dv)
    dv.add(f"{col_letter}2:{col_letter}{last_row}")


# ---------------------------------------------------------------- registers
# The firm's Register Template.xlsx: the same nineteen columns on all three
# sheets, so one row shape serves RORC, ROND and RONS.
REG_HEADERS = [
    "Individual (I) / Corporate (C)",
    "Full name or entity name",
    "Residential address or registered office",
    "ID card or passport no.",
    "Nationality",
    "Date of Birth (DD/MM/YYYY)",
    "Aliases",
    "UEN",
    "Legal form",
    "Jurisdiction",
    "Statute the entity is registered under",
    "Corporate entity register of members",
    "Date of becoming",
    "Date of cessation",
    "Date of Entry/Update",
    "Changes (if applicable)",
    "Notice Sent",
    "Confirmation Received",
    "Remarks",
]
REG_WIDTHS = [13, 30, 40, 18, 14, 15, 20, 14, 18, 16, 28, 26, 15, 15, 16, 30, 14, 16, 30]


def build_registers(path):
    wb = Workbook()
    wb.remove(wb.active)
    for name in ("RORC", "ROND", "RONS"):
        ws = wb.create_sheet(name)
        style_header(ws, REG_HEADERS, REG_WIDTHS)
        add_list_validation(ws, "A", ["I", "C"],
                            "I for an individual, C for a corporate entity.")
        ws.sheet_properties.tabColor = NAVY
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"
    wb.properties.title = "Registers of Registrable Controllers, Nominee Directors and Nominee Shareholders"
    wb.save(path)
    return path


# ------------------------------------------------------- share certificates
RSC_HEADERS = [
    "Certificate No.", "Class", "No. of Shares", "Company Name", "Company UEN",
    "Share Issued to", "Identification type", "Identification Number", "Address",
    "Portfolio", "Date Issued", "Status",
    "Details of transfers (e.g. transferor name,date of transfer)",
    "New Certificate Number", "Certificate Surrendered Number",
]
RSC_WIDTHS = [13, 14, 13, 30, 14, 30, 16, 20, 44, 10, 15, 17, 42, 18, 20]

RSC_STATUSES = [
    ["Active", "The share certificate is considered active when the shareholder continues to hold the shares without any changes in ownership."],
    ["Surrendered", "Similar to the “Cancelled” status, this status indicates that the shareholder has willingly surrendered their share certificate and ownership rights."],
    ["Repurchased", "In some cases, a company may buy back its own shares from shareholders. The share certificate's status would be marked as “Repurchased.”"],
    ["Unclaimed", "If a shareholder's contact information is outdated or incorrect, and the company is unable to reach them for an extended period, the share certificate may be considered “Unclaimed.”"],
    ["Transferee Pending", "When a share transfer is initiated but not yet completed, the status may be temporarily listed as “Transferee Pending.”"],
]

ID_LABELS = ["NRIC No.", "FIN No.", "Passport No.", "UEN", "Company No."]


def build_share_register(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "REGISTER"
    style_header(ws, RSC_HEADERS, RSC_WIDTHS)
    # Certificate No. is text so 001 keeps its zeros
    for r in range(2, 42):
        ws.cell(row=r, column=1).number_format = "@"
        ws.cell(row=r, column=3).number_format = "#,##0"
        ws.cell(row=r, column=3).alignment = Alignment(horizontal="right", vertical="top")
        ws.cell(row=r, column=11).number_format = "d mmmm yyyy"
    add_list_validation(ws, "G", ID_LABELS,
                        "Must match the label printed on the certificate.")
    add_list_validation(ws, "L", [s[0] for s in RSC_STATUSES],
                        "See the STATUS sheet for what each one means.")
    ws.sheet_properties.tabColor = NAVY
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.print_title_rows = "1:1"

    st = wb.create_sheet("STATUS")
    style_header(st, ["Status", "Definition"], [22, 110], rows_to_prime=0)
    for i, (name, desc) in enumerate(RSC_STATUSES, start=2):
        a = st.cell(row=i, column=1, value=name)
        b = st.cell(row=i, column=2, value=desc)
        for c in (a, b):
            c.font, c.alignment, c.border = BODY_FONT, BODY_ALIGN, BORDER
        st.row_dimensions[i].height = 42
    st.auto_filter.ref = None
    st.sheet_properties.tabColor = "7F7F7F"

    wb.properties.title = "Register of Share Certificates"
    wb.save(path)
    return path


if __name__ == "__main__":
    a = build_registers(os.path.join(OUT, "Company Registers (RORC ROND RONS) - TEMPLATE.xlsx"))
    b = build_share_register(os.path.join(OUT, "Register of Share Certificates - TEMPLATE.xlsx"))
    print("wrote", a)
    print("wrote", b)
