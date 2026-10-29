#!/usr/bin/env python3
"""Rebuild Form 45 and Form 45B from ACRA's prescribed text.

Form 45  : Companies Regulations, Second Schedule — version in force from 6 May 2026
           (adds the CDSA 1992 conviction limb, the (bc) legitimate-use undertaking,
           and carries the LLP/VCC/SFA limbs and the (ba) CSP nominee / (bb) EP items).
Form 45B : version 9 June 2025 (adds the s155B debarment statement).

Rewrites the paragraph span from "I, the undermentioned person, hereby consent to act as
a director/secretary …" to the following "Date: ____" line, keeping everything else in the
document untouched (headers, footers, styles, the other sections of the master pack).

Usage:
    python3 tools/update_consent_forms.py            # update every known target in place
    python3 tools/update_consent_forms.py --dry-run  # report only
"""
import base64, io, re, sys, zipfile, shutil
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
DRY = "--dry-run" in sys.argv

DOCX_TARGETS = [
    "Client Documents by Stage/AW Master Incorp Template Pack.docx",
    "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/B - Form 45 - Consent to act as Director.docx",
    "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/C - Form 45B - Consent to act as Secretary.docx",
    "Templates/AW Master Incorp Template Pack.docx",
    # Templates/pack/* (legacy Python-engine templates) are deliberately NOT touched: they are
    # scanned-layout documents with a different structure and the engine that reads them is retired.
]
HTML_TARGET = "Incorporation Docs Generator.html"
HTML_EMBEDS = {
    "B - Form 45 - Consent to act as Director.docx": "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/B - Form 45 - Consent to act as Director.docx",
    "C - Form 45B - Consent to act as Secretary.docx": "Client Documents by Stage/2 - Confirmation and signing pack (before lodging with ACRA)/C - Form 45B - Consent to act as Secretary.docx",
}

RPR = ('<w:rPr><w:rFonts w:ascii="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman"/>'
       '{b}<w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>')

def para(text, after=80, ind=None, bold=False, jc="both"):
    """One flat paragraph in the house style. '\t' becomes <w:tab/>."""
    ppr = f'<w:pPr><w:spacing w:after="{after}"/>'
    if ind:
        ppr += f'<w:ind w:left="{ind[0]}" w:hanging="{ind[1]}"/>'
    ppr += f'<w:jc w:val="{jc}"/></w:pPr>'
    rpr = RPR.format(b='<w:b/><w:bCs/>' if bold else '')
    runs = []
    for i, chunk in enumerate(text.split("\t")):
        if i:
            runs.append(f'<w:r>{rpr}<w:tab/></w:r>')
        if chunk:
            runs.append(f'<w:r>{rpr}<w:t xml:space="preserve">{escape(chunk)}</w:t></w:r>')
    return f'<w:p>{ppr}{"".join(runs)}</w:p>'

# indent levels (twips): (left, hanging)
L1, L2, L3, L4 = (1080, 720), (1800, 600), (2520, 600), (3240, 720)

def body(t, after=120):      return para(t, after)
def l1(t):                   return para(t, ind=L1)
def l2(t):                   return para(t, ind=L2)
def l3(t):                   return para(t, ind=L3)
def l4(t):                   return para(t, ind=L4)

def particulars(role, prefix, office_address=False):
    """office_address=True puts the merged address on the Contact Address line (the secretary's
    directory address is Assembly Works' office, not a residence) and leaves Residential blank."""
    res = "______________________________________________" if office_address else f"«{prefix}_Address»"
    con = f"«{prefix}_Address»" if office_address else "______________________________________________"
    return [
        para(" ", after=0),
        para(f"Name:  «{prefix}_Name»", after=40),
        para(f"Residential Address:  {res}", after=40),
        para(f"Contact Address:  {con}", after=40),
        para(f"*NRIC / Passport No.:  «{prefix}_NRIC»", after=40),
        para(f"Nationality:  «{prefix}_Nationality»", after=160),
        para("____________________________________", after=60),
        para(f"«{prefix}_Name»", after=40, bold=True),
        para(role, after=120),
        para("Dated this ________ day of ____________________ 20____", after=120),
    ]

FORM45 = [
    body("I, the undermentioned person, hereby consent to act as a director of the abovenamed company "
         "with effect from «Director_Appointment_Date» and declare that:"),
    l1("(a)\tI am not disqualified from acting as a director, in that:"),
    l2("(i)\tI am not below 18 years of age and that I am otherwise of full legal capacity."),
    l2("(ii)\tWithin a period of 3 years preceding the date of this statement I have not had any "
       "disqualification order made by the General Division of the High Court of Singapore against me "
       "under section 149A(1) of the Companies Act 1967 (“the Act”), section 60(1) of the Limited "
       "Liability Partnerships Act 2005 (“the LLP Act”) or section 57(1) of the Variable Capital "
       "Companies Act 2018 (“the VCC Act”)."),
    l2("(iii)\tWithin a period of 5 years preceding the date of this statement I have not had any "
       "disqualification order made by the General Division of the High Court of Singapore against me "
       "under section 149(1) or 154(2) of the Act, section 59(1) or 61(2) of the LLP Act, or "
       "section 56(1) or 58(2) of the VCC Act."),
    l2("*(iv)\tThat within a period of 5 years preceding 12th November 1993 I have not been convicted "
       "whether within or without Singapore, of any offence —"),
    l3("(A)\tin connection with the promotion, formation or management of a corporation;"),
    l3("(B)\tinvolving fraud or dishonesty punishable on conviction with imprisonment for 3 months or more; or"),
    l3("(C)\tunder section 157 (failure to act honestly and diligently as a director or making improper "
       "use of company information for gain) of the Act; and"),
    l2("(v)\tThat within a period of 5 years preceding the date of this statement, I have not been —"),
    l3("(A)\tconvicted of any offence, whether in Singapore or elsewhere, involving fraud or dishonesty "
       "punishable with imprisonment for 3 months or more;"),
    l3("(B)\tconvicted of any offence under Part 12 of the Securities and Futures Act 2001, where the "
       "conviction was on or after 1 July 2015;"),
    l3("(C)\tconvicted of an offence under section 50, 51, 53, 54, 55 or 55A of the Corruption, Drug "
       "Trafficking and Other Serious Crimes (Confiscation of Benefits) Act 1992, where the conviction "
       "is on or after 6 May 2026;"),
    l3("(D)\timposed a civil penalty under section 232 of the Securities and Futures Act 2001 on or "
       "after 1 July 2015;"),
    l3("(E)\tremoved from an office or employment as a director or executive officer of a holder of a "
       "capital markets services licence pursuant to a direction under section 97(1A) of the Securities "
       "and Futures Act 2001;"),
    l3("(F)\tremoved as a director, executive officer or chief executive officer of a person mentioned "
       "in section 99(1) of the Securities and Futures Act 2001, in compliance with a condition imposed "
       "on the person under section 99(4) of that Act; and"),
    l3("(G)\tsubject to a prohibition order (as defined in section 2(1) of the VCC Act)."),
    l2("(vi)\tThat —"),
    l3("(A)\tI have not been convicted of 3 or more offences under the Act in relation to any requirement "
       "to file with, deliver or send any return, account or other document to the Registrar, or give "
       "notice of any matter to the Registrar; or if I have been convicted for such offences, the last of "
       "such convictions did not take place during the period of 5 years preceding the date of this statement;"),
    l3("(B)\tI have not had 3 or more orders of the General Division of the High Court of Singapore made "
       "against me under section 13 or 399 of the Act in relation to any requirement to file with, deliver "
       "or send any return, account or other document to the Registrar, or give notice of any matter to the "
       "Registrar; or if I have had such orders made against me, the last of those orders was not made "
       "during the period of 5 years preceding the date of this statement;"),
    l3("(C)\tI am not an undischarged bankrupt under section 148(1) of the Act;"),
    l3("(D)\tI have not been a director of 3 or more companies which names had been struck off the "
       "register under section 344 of the Act within a period of 5 years preceding the date of this "
       "statement; or I have been a director of 3 or more such companies but one of the following applies:"),
    l4("(DA)\tI had not been a director of at least 3 of those companies at the time their names were so struck off;"),
    l4("(DB)\tthe period during which I was disqualified from acting as a director of a company under "
       "section 155A(1) of the Act has expired;"),
    l3("(E)\tthere is currently no debarment order under section 155B of the Act or section 59 of the "
       "VCC Act (read with section 155B of the Act) against me;"),
    l3("(F)\tI have not been convicted of 3 or more offences under the VCC Act in relation to any "
       "requirement to file with, deliver or send any return, account or other document to the Registrar "
       "of Variable Capital Companies, or give notice of any matter to that Registrar; or if I have been "
       "convicted for such offences, the last of such convictions did not take place during the period of "
       "5 years preceding the date of this statement;"),
    l3("(G)\tI have not had 3 or more orders of the General Division of the High Court of Singapore made "
       "against me under section 12 or 160 of the VCC Act in relation to any requirement to file with, "
       "deliver or send any return, account or other document to the Registrar of Variable Capital "
       "Companies, or give notice of any matter to that Registrar; or if I have had such orders made "
       "against me, the last of those orders was not made during the period of 5 years preceding the date "
       "of this statement; and"),
    l3("(H)\tI have not been a director of a variable capital company that has been struck off under "
       "section 344 of the Act (as applied by section 130B of the VCC Act) at the time when the name of "
       "the variable capital company had been struck off the register; or I have been a director of such "
       "variable capital company (“VCC A”) at the time the name of VCC A had been struck off the register "
       "but one of the following applies:"),
    l4("(HA)\tI was not, within a period of 5 years immediately before the date on which the name of "
       "VCC A was struck off the register, a director of not less than 2 other variable capital companies "
       "the names of which have been struck off the register;"),
    l4("(HB)\tI was, within a period of 5 years immediately before the date on which the name of VCC A "
       "was struck off the register, a director of not less than 2 other variable capital companies the "
       "names of which have been struck off the register, but I was not a director of at least 2 of such "
       "variable capital companies at the time their names were so struck off;"),
    l4("(HC)\tthe period during which I was disqualified from acting as a director of a variable capital "
       "company under section 60(1) of the VCC Act has expired."),
    l2("(vii)\tBy virtue of the foregoing I am not disqualified from acting as a director of the abovenamed company."),
    l1("(b)\tI am aware of and undertake to abide by my duties, responsibilities and liabilities specified "
       "in the Act as well as under the common law where applicable, including the following key "
       "administrative and substantive duties, that is, to:"),
    l2("(i)\tdischarge my responsibilities in the company;"),
    l2("(ii)\tensure that I have a reasonable degree of skill and knowledge to handle the affairs of the company;"),
    l2("(iii)\tact honestly and be reasonably diligent in discharging my duties and act in the interest "
       "of the company without putting myself in a position of conflict of interest;"),
    l2("(iv)\temploy the powers and assets that I am entrusted with for the proper purposes of the "
       "company and not for any collateral purpose;"),
    l2("(v)\tensure that the company and I comply with all the requirements and obligations under the "
       "Act including those in respect of meetings, requisitions, resolutions, accounts, reports, "
       "statements, records and other documents on the company, filing and notices and any other "
       "prerequisites; and"),
    l2("(vi)\taccount to the shareholders for my conduct of the affairs of the company and make such "
       "disclosures that are incumbent upon me under the Act."),
    l1("*(ba)\tI am acting as a nominee director of the abovenamed company by way of business, and I am "
       "a registered corporate service provider providing the corporate service of acting, or arranging "
       "for another person to act, as a director of a corporation; or my acting is arranged by a "
       "registered corporate service provider for that corporate service."),
    l1("*(bb)\tI am an Employment Pass holder and permission has been obtained from the Ministry of "
       "Manpower for me to take on this directorship."),
    l1("(bc)\tBy executing this form, I acknowledge that I am aware of my obligations under the Act and "
       "undertake to use this company only for legitimate business purposes in compliance with all "
       "applicable laws. I understand that any misuse of this company for unlawful purposes, including "
       "money laundering, the commission of fraud, the conduct of scams or the carrying out of activities "
       "prejudicial to the public peace, welfare or good order in Singapore may result in regulatory or "
       "legal action."),
    l1("(c)\tThat —"),
    l2("*(i)\tI have read and understood the above statements; or"),
    l2("*(ii)\tthe above statements were interpreted to me in ______________________ (state "
       "language/dialect) by ______________________ (state name)"),
    body("before I executed this form and I confirm that the statements are true. I am also aware that "
         "I can be prosecuted in Court if I willfully give any information on this form which is false."),
    *particulars("Director", "Director"),
    para("* Delete where inapplicable.", after=0),
]

FORM45B = [
    l1("1.\tI, the undermentioned person, hereby consent to act as a secretary of the abovenamed "
       "company with effect from «Secretary_Appointment_Date»."),
    l1("†2.\tI am a qualified person under section 171(1AA) of the Companies Act 1967 (“the Act”) by "
       "virtue of my being —"),
    l2("*(i)\ta secretary of a company for at least 3 years of the 5 years immediately preceding the "
       "abovementioned date of my appointment as secretary of the abovenamed company."),
    l2("*(ii)\ta qualified person under the Legal Profession Act 1966."),
    l2("*(iii)\ta public accountant."),
    l2("*(iiia)\ta member of the Institute of Singapore Chartered Accountants (formerly known as the "
       "Institute of Certified Public Accountants of Singapore)."),
    l2("*(iv)\ta member of the Chartered Secretaries Institute of Singapore."),
    l2("*(v)\ta member of the Association of International Accountants (Singapore Branch)."),
    l2("*(vi)\ta member of The Institute of Company Accountants, Singapore."),
    l1("3.\tThere is currently no debarment order under section 155B of the Act in force against me."),
    *particulars("Secretary", "Secretary", office_address=True),
    para("† To be completed by secretaries of public companies only or by secretaries of private "
         "companies appointed under section 171(1AB) of the Act.", after=40),
    para("* Delete where inapplicable.", after=0),
]

P_RE = re.compile(r'<w:p[ >].*?</w:p>', re.S)

def ptext(p):
    return ''.join(re.findall(r'<w:t[^>]*>(.*?)</w:t>', p, flags=re.S))

def replace_span(xml, start_marker, new_paras):
    """Replace paragraphs from the one containing start_marker up to and including the next
    'Date: ___' paragraph. Returns (xml, replaced_count) — count 0 means marker not found."""
    paras = list(P_RE.finditer(xml))
    start = next((i for i, m in enumerate(paras) if start_marker in ptext(m.group(0))), None)
    if start is None:
        return xml, 0
    end = next(i for i in range(start, len(paras)) if ptext(paras[i].group(0)).startswith("Date"))
    # also swallow footnotes a previous run of this script may have left after the date line
    while end + 1 < len(paras) and ptext(paras[end + 1].group(0)).lstrip().startswith(("* Delete", "† To be")):
        end += 1
    a, b = paras[start].start(), paras[end].end()
    return xml[:a] + "".join(new_paras) + xml[b:], end - start + 1

def update_docx_bytes(data):
    zin = zipfile.ZipFile(io.BytesIO(data))
    xml = zin.read("word/document.xml").decode("utf-8")
    xml, n45 = replace_span(xml, "hereby consent to act as a director", FORM45)
    xml, n45b = replace_span(xml, "hereby consent to act as a secretary", FORM45B)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, xml.encode("utf-8") if item.filename == "word/document.xml" else zin.read(item.filename))
    return out.getvalue(), n45, n45b

def main():
    for rel in DOCX_TARGETS:
        p = ROOT / rel
        if not p.exists():
            print(f"skip (missing): {rel}"); continue
        new, n45, n45b = update_docx_bytes(p.read_bytes())
        print(f"{rel}: Form 45 span={n45} paras, Form 45B span={n45b} paras")
        if not DRY and (n45 or n45b):
            p.write_bytes(new)

    html_path = ROOT / HTML_TARGET
    html = html_path.read_text(encoding="utf-8")
    for key, src in HTML_EMBEDS.items():
        b64 = base64.b64encode((ROOT / src).read_bytes()).decode()
        pat = re.compile(r'("' + re.escape(key) + r'"\s*:\s*")[A-Za-z0-9+/=]+(")')
        html, n = pat.subn(lambda m: m.group(1) + b64 + m.group(2), html, count=1)
        print(f"{HTML_TARGET}: {key} re-embedded x{n}")
    if not DRY:
        html_path.write_text(html, encoding="utf-8")

if __name__ == "__main__":
    main()
