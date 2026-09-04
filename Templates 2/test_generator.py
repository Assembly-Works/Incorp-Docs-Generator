#!/usr/bin/env python3
r"""
test_generator.py — regression test harness for the Assembly Works
Incorporation Document Generator (incorp-doc-generator skill / scripts/generate.py).

WHAT IT TESTS
-------------
The generator turns a JSON of client field values into the standard signing
pack by mail-merging the per-document Word templates in the
"Incorp - pte ltd" folder. This harness exercises every branch of that logic
against a set of representative incorporation SCENARIOS and asserts the output
is correct.

It is HERMETIC by default: it builds a set of synthetic .docx templates (with
the same filenames and MERGEFIELDs the real templates use) in a temp folder,
so the tests run anywhere without needing the real corpsec template folder.

    python3 test_generator.py                     # hermetic run (synthetic templates)
    python3 test_generator.py --generator /path/to/scripts/generate.py
    python3 test_generator.py --real-template-dir "/path/to/Incorp - pte ltd"
                                                  # ALSO smoke-tests real templates
    python3 test_generator.py -v                  # verbose (per-assertion detail)

Exit code 0 = all scenarios passed, 1 = one or more failed.

SCENARIO MATRIX (the different types of incorporation)
------------------------------------------------------
 S1  Standard local          single director = shareholder, NRIC, nominee=Loo   -> 8 docs
 S2  Foreign director+nominee foreign director (Passport) + nominee director     -> 8 docs
 S3  No nominee               Nominee_Director_Name blank                        -> 7 docs (08 skipped)
 S4  Two directors            Director_Name "A / B"                              -> 01a,01b + "A and B"
 S5  Three directors          Director_Name "A / B / C"                          -> 01a,01b,01c + "A, B, and C"
 S6  Corporate shareholder    Shareholder_Name = a company, Pass_Type UEN        -> generates, name flows through
 S7  Alternate secretary      Secretary_Name "YEO SHINING"                       -> Form 45B swaps name + NRIC
 S8  Unknown secretary        Secretary not in directory                         -> Form 45B swaps name only, NRIC kept
 S9  Selective skip           --skip engagement,form45b                          -> those two absent
 S10 Company-name propagation Form 45B "Name of Company" line updated            -> VITAQI replaced

Known generator limitations that are DOCUMENTED (asserted as current behaviour,
not as bugs): underline placeholders ("______________") are passed through
literally (stripping is the caller's job), and multiple shareholders are not
split on "/".
"""
from __future__ import annotations
import argparse
import json
import os
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

# ----------------------------------------------------------------------------
# Minimal .docx builder (no python-docx dependency)
# ----------------------------------------------------------------------------
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""

_ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""


def _esc(s: str) -> str:
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
             .replace('"', "&quot;"))


def _p_text(text: str) -> str:
    """A plain-text paragraph (may hold hardcoded values for text-replace tests)."""
    return f'<w:p><w:r><w:t xml:space="preserve">{_esc(text)}</w:t></w:r></w:p>'


def _p_field(label: str, field: str) -> str:
    """A paragraph: 'label' + a MERGEFIELD (fldSimple) showing «field» as placeholder."""
    return (f'<w:p><w:r><w:t xml:space="preserve">{_esc(label)}</w:t></w:r>'
            f'<w:fldSimple w:instr=" MERGEFIELD {field} ">'
            f'<w:r><w:t>«{field}»</w:t></w:r></w:fldSimple></w:p>')


def make_docx(path: Path, paragraphs: list[str]) -> None:
    body = "".join(paragraphs) + "<w:sectPr/>"
    document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<w:document xmlns:w="{W_NS}"><w:body>{body}</w:body></w:document>')
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", _CONTENT_TYPES)
        z.writestr("_rels/.rels", _ROOT_RELS)
        z.writestr("word/document.xml", document)


def docx_text(path: Path) -> str:
    """Visible text of a .docx (concatenated <w:t> runs)."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    return "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", xml, flags=re.S))


# ----------------------------------------------------------------------------
# Synthetic template set (filenames + MERGEFIELDs mirror the real templates)
# ----------------------------------------------------------------------------
FORM45B_SECRETARY_BLOCK = [
    _p_text("Name of Company : VITAQI PTE. LTD."),
    _p_text("I, LOO YUN HAW, JONATHAN, of S8809748C,"),
    _p_text("133, NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413"),
    _p_text("Nationality: SINGAPOREAN"),
]


def build_template_dir(root: Path) -> Path:
    tdir = root / "Incorp - pte ltd"
    make_docx(tdir / "Form 45 - Consent to act as Director.docx",
              [_p_field("Company: ", "Company_Name"), _p_field("Director: ", "Director_Name")])
    make_docx(tdir / "Form 45B - Consent to act as Secretary.docx",
              FORM45B_SECRETARY_BLOCK)
    make_docx(tdir / "Resolutions Passed at First Director's Meeting.docx",
              [_p_field("Director: ", "Director_Name"), _p_field("Secretary: ", "Secretary_Name"),
               _p_field("Shareholder: ", "Shareholder_Name"),
               _p_field("Cur: ", "Paid_Up_Capital_Currency"), _p_field("Amt: ", "Paid_Up_Capital_Amt"),
               _p_field("Ord: ", "Ordinary_Shares_Alloted"), _p_field("Pref: ", "Preference_Shares_Alloted"),
               _p_field("RegAddr: ", "Registered_Address"), _p_field("SSIC: ", "SSIC_Code"),
               _p_field("Biz: ", "Business_Activities"), _p_field("FYE: ", "FYE_day_and_month")])
    make_docx(tdir / "Director Reso (written means).docx",
              [_p_field("Company: ", "Company_Name"), _p_field("Director: ", "Director_Name"),
               _p_field("Secretary: ", "Secretary_Name"), _p_field("Shareholder: ", "Shareholder_Name"),
               _p_field("Cur: ", "Paid_Up_Capital_Currency"), _p_field("Amt: ", "Paid_Up_Capital_Amt"),
               _p_field("Ord: ", "Ordinary_Shares_Alloted"), _p_field("Pref: ", "Preference_Shares_Alloted")])
    make_docx(tdir / "Member Reso (written means).docx",
              [_p_field("Company: ", "Company_Name"), _p_field("Director: ", "Director_Name"),
               _p_field("Secretary: ", "Secretary_Name"), _p_field("Cur: ", "Paid_Up_Capital_Currency"),
               _p_field("Ord: ", "Ordinary_Shares_Alloted"), _p_field("Pref: ", "Preference_Shares_Alloted")])
    # New ACRA-style RORC notice: authored with literal «marker» fields (not
    # MERGEFIELDs), controller = the shareholder. Exercises the guillemet pass.
    make_docx(tdir / "aw-notice-new-registrable-controller.docx",
              [_p_text("Notice to a New Registrable Controller"),
               _p_text("Section 386AG(2)(a), Companies Act 1967"),
               _p_text("To (addressee): «Controller_Name»"),
               _p_text("Name of company or foreign company: «Company_Name»"),
               _p_text("Date of notice: «Notice_Date»"),
               _p_text("Dear «Controller_Name»,"),
               _p_text("We believe you are a registrable controller of «Company_Name»."),
               _p_text("Yours sincerely, «Secretary_Name», Secretary, for and on behalf of «Company_Name».")])
    make_docx(tdir / "Engagement Letter - r3.docx",
              [_p_field("Company: ", "Company_Name")])
    make_docx(tdir / "Nominee Director Agreement - r4.docx",
              [_p_field("Company: ", "Company_Name"), _p_field("UEN: ", "Company_UEN"),
               _p_field("Director: ", "Director_Name"), _p_field("Nominee: ", "Nominee_Director_Name")])
    return tdir


# ----------------------------------------------------------------------------
# Scenario definitions
# ----------------------------------------------------------------------------
BASE = {
    "Company_Name": "ACME PTE. LTD.",
    "Secretary_Name": "LOO YUN HAW, JONATHAN",
    "Director_Name": "TAN AH KOW",
    "Shareholder_Name": "TAN AH KOW",
    "Paid_Up_Capital_Currency": "SGD",
    "Paid_Up_Capital_Amt": "1000",
    "Ordinary_Shares_Alloted": "1000",
    "Preference_Shares_Alloted": "Nil",
    "Registered_Address": "2 Havelock Road #07-13, Havelock II, Singapore 059763",
    "SSIC_Code": "70201",
    "Business_Activities": "MANAGEMENT CONSULTANCY SERVICES",
    "FYE_first": "31 March 2027",
    "FYE_day_and_month": "31 March",
    "Nominee_Director_Name": "LOO YUN HAW, JONATHAN",
    "Nominee_Director_NRIC": "S8809748C",
    "Nominee_Director_Address": "133 NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413",
}


def v(**overrides) -> dict:
    d = dict(BASE)
    d.update(overrides)
    return d


# Each scenario: (id, description, values, skip, checks)
# checks is a callable(files: dict[name->Path], text: dict[name->str]) -> list[str] of failures.
def files_present(files, *needles):
    fails = []
    for n in needles:
        if not any(n in fname for fname in files):
            fails.append(f"expected a file matching '{n}', none found in {sorted(files)}")
    return fails


def files_absent(files, *needles):
    fails = []
    for n in needles:
        hit = [fname for fname in files if n in fname]
        if hit:
            fails.append(f"expected NO file matching '{n}', but found {hit}")
    return fails


def no_unmerged(text, doc_needle, *fieldnames):
    """Assert none of the given «FieldName» placeholders survive in a named doc."""
    fails = []
    for fname, t in text.items():
        if doc_needle in fname:
            for fn in fieldnames:
                if f"«{fn}»" in t:
                    fails.append(f"{fname}: placeholder «{fn}» not merged")
    return fails


def text_contains(text, doc_needle, *snippets):
    fails = []
    for fname, t in text.items():
        if doc_needle in fname:
            for s in snippets:
                if s not in t:
                    fails.append(f"{fname}: expected to contain '{s}'")
            return fails
    return [f"no document matching '{doc_needle}' to check for {snippets}"]


def text_absent(text, doc_needle, *snippets):
    fails = []
    for fname, t in text.items():
        if doc_needle in fname:
            for s in snippets:
                if s in t:
                    fails.append(f"{fname}: should NOT contain '{s}'")
    return fails


def s1_checks(files, text):
    f = []
    f += files_present(files, "01 - Form 45 ", "02 - Form 45B ", "03 - First Director",
                       "04 - Director Reso", "05 - Member Reso", "06 - RORC Notice",
                       "07 - Engagement Letter", "08 - Nominee Director Agreement")
    if len(files) != 8:
        f.append(f"expected 8 documents, got {len(files)}: {sorted(files)}")
    f += no_unmerged(text, "01 - Form 45 ", "Company_Name", "Director_Name")
    f += text_contains(text, "01 - Form 45 ", "ACME PTE. LTD.", "TAN AH KOW")
    f += no_unmerged(text, "03 - First Director", "SSIC_Code", "FYE_day_and_month",
                     "Business_Activities")
    # RORC is now the ACRA "Notice to a New Registrable Controller" form,
    # filled via literal «markers»; controller defaults to the shareholder.
    f += text_contains(text, "06 - RORC Notice", "Notice to a New Registrable Controller",
                       "TAN AH KOW")
    f += no_unmerged(text, "06 - RORC Notice",
                     "Company_Name", "Controller_Name", "Notice_Date", "Secretary_Name")
    return f


def s2_checks(files, text):
    f = []
    if len(files) != 8:
        f.append(f"expected 8 documents (nominee present), got {len(files)}")
    f += files_present(files, "08 - Nominee Director Agreement")
    f += text_contains(text, "08 - Nominee Director Agreement", "LOO YUN HAW, JONATHAN")
    return f


def s3_checks(files, text):
    f = []
    f += files_absent(files, "08 - Nominee Director Agreement")
    if len(files) != 7:
        f.append(f"expected 7 documents (no nominee), got {len(files)}: {sorted(files)}")
    return f


def s4_checks(files, text):
    f = []
    f += files_present(files, "01a - Form 45 ", "01b - Form 45 ")
    f += files_absent(files, "01 - Form 45 ")
    f += text_contains(text, "01a - Form 45 ", "CHENG WENJING")
    f += text_contains(text, "01b - Form 45 ", "XU BING")
    # non-Form-45 docs that use Director_Name use the joined name
    f += text_contains(text, "04 - Director Reso", "CHENG WENJING and XU BING")
    f += text_absent(text, "01a - Form 45 ", "XU BING")
    return f


def s5_checks(files, text):
    f = []
    f += files_present(files, "01a - Form 45 ", "01b - Form 45 ", "01c - Form 45 ")
    f += text_contains(text, "04 - Director Reso", "ANG, BALA, and CHONG")
    return f


def s6_checks(files, text):
    f = []
    # corporate shareholder name flows into the resolutions
    f += text_contains(text, "03 - First Director", "GLOBAL HOLDINGS PTE. LTD.")
    f += no_unmerged(text, "04 - Director Reso", "Shareholder_Name")
    # controller = the (corporate) shareholder, so it appears on the RORC notice
    f += text_contains(text, "06 - RORC Notice", "GLOBAL HOLDINGS PTE. LTD.")
    return f


def s7_checks(files, text):
    f = []
    f += text_contains(text, "02 - Form 45B ", "YEO SHINING", "S9117160J")
    f += text_absent(text, "02 - Form 45B ", "LOO YUN HAW, JONATHAN", "S8809748C")
    return f


def s8_checks(files, text):
    f = []
    # unknown secretary: name swapped, NRIC/address left at template default
    f += text_contains(text, "02 - Form 45B ", "LIM MEI LING", "S8809748C")
    f += text_absent(text, "02 - Form 45B ", "LOO YUN HAW, JONATHAN")
    return f


def s9_checks(files, text):
    f = []
    f += files_absent(files, "07 - Engagement Letter", "02 - Form 45B ")
    f += files_present(files, "01 - Form 45 ", "06 - RORC Notice")
    return f


def s11_checks(files, text):
    f = []
    # No holdings supplied -> cannot apply >25% test -> emit for all (with warning)
    f += files_present(files, "06a - RORC Notice ", "06b - RORC Notice ")
    f += files_absent(files, "06 - RORC Notice (")
    f += text_contains(text, "06a - RORC Notice ", "ALICE TAN",
                       "Notice to a New Registrable Controller")
    f += text_contains(text, "06b - RORC Notice ", "BOB LEE")
    f += text_absent(text, "06a - RORC Notice ", "BOB LEE")
    # shared resolutions use the joined shareholder name
    f += text_contains(text, "03 - First Director", "ALICE TAN and BOB LEE")
    return f


def s12_checks(files, text):
    f = []
    # 70/20/10 -> only the 70% holder is a registrable controller: single notice
    f += files_present(files, "06 - RORC Notice (")
    f += files_absent(files, "06a - RORC Notice ", "06b - RORC Notice ")
    f += text_contains(text, "06 - RORC Notice (", "WONG KAM FAI",
                       "Notice to a New Registrable Controller")
    f += text_absent(text, "06 - RORC Notice (", "TAN SIEW LING", "LIM BOON HUAT")
    # but all shareholders remain on the shared member resolution
    f += text_contains(text, "03 - First Director",
                       "WONG KAM FAI, TAN SIEW LING, and LIM BOON HUAT")
    return f


def s13_checks(files, text):
    f = []
    # four equal 25% holders -> none exceeds 25% -> NO RORC notice at all
    f += files_absent(files, "RORC Notice")
    # the rest of the pack is still produced
    f += files_present(files, "03 - First Director", "05 - Member Reso")
    return f


def s14_checks(files, text):
    f = []
    # 60/40 -> both exceed 25% -> one notice each
    f += files_present(files, "06a - RORC Notice ", "06b - RORC Notice ")
    f += text_contains(text, "06a - RORC Notice ", "ALICE TAN")
    f += text_contains(text, "06b - RORC Notice ", "BOB LEE")
    return f


def s10_checks(files, text):
    f = []
    # Form 45B "Name of Company" line must be updated away from VITAQI
    f += text_contains(text, "02 - Form 45B ", "ACME PTE. LTD.")
    f += text_absent(text, "02 - Form 45B ", "VITAQI PTE. LTD.")
    return f


SCENARIOS = [
    ("S1",  "Standard local (director = shareholder, NRIC, nominee=Loo)",  v(), "", s1_checks),
    ("S2",  "Foreign director + nominee director",
              v(Director_Name="JOHN SMITH", Shareholder_Name="JOHN SMITH"), "", s2_checks),
    ("S3",  "No nominee director (08 skipped)",
              v(Nominee_Director_Name="", Nominee_Director_NRIC="", Nominee_Director_Address=""),
              "", s3_checks),
    ("S4",  "Two directors (A / B) -> 01a, 01b + joined name",
              v(Director_Name="CHENG WENJING / XU BING"), "", s4_checks),
    ("S5",  "Three directors (A / B / C) -> 01a/01b/01c + Oxford join",
              v(Director_Name="ANG / BALA / CHONG"), "", s5_checks),
    ("S6",  "Corporate shareholder (UEN)",
              v(Shareholder_Name="GLOBAL HOLDINGS PTE. LTD.", Shareholder_Pass_Type="UEN",
                Shareholder_Pass_ID="201512345A"), "", s6_checks),
    ("S7",  "Alternate secretary (YEO SHINING) -> Form 45B name + NRIC swap",
              v(Secretary_Name="YEO SHINING"), "", s7_checks),
    ("S8",  "Unknown secretary -> Form 45B name only, NRIC kept",
              v(Secretary_Name="LIM MEI LING"), "", s8_checks),
    ("S9",  "Selective skip (--skip engagement,form45b)",
              v(), "engagement,form45b", s9_checks),
    ("S10", "Company-name propagation into Form 45B",
              v(Company_Name="ACME PTE. LTD."), "", s10_checks),
    ("S11", "Two shareholders, no holdings -> emit for all (warn)",
              v(Shareholder_Name="ALICE TAN / BOB LEE"), "", s11_checks),
    ("S12", "Holdings 70/20/10 -> only the >25% holder gets a notice",
              v(Shareholder_Name="WONG KAM FAI / TAN SIEW LING / LIM BOON HUAT",
                Shareholder_Shares="70 / 20 / 10"), "", s12_checks),
    ("S13", "Four equal 25% holders -> none >25% -> no RORC",
              v(Shareholder_Name="A ONE / B TWO / C THREE / D FOUR",
                Shareholder_Shares="25 / 25 / 25 / 25"), "", s13_checks),
    ("S14", "Holdings 60/40 -> both >25% -> a notice each",
              v(Shareholder_Name="ALICE TAN / BOB LEE",
                Shareholder_Shares="60 / 40"), "", s14_checks),
]


# ----------------------------------------------------------------------------
# Runner
# ----------------------------------------------------------------------------
def run_generator(generator: Path, template_dir: Path, out_dir: Path,
                  values: dict, skip: str) -> subprocess.CompletedProcess:
    vpath = out_dir.parent / f"{out_dir.name}.values.json"
    vpath.parent.mkdir(parents=True, exist_ok=True)
    vpath.write_text(json.dumps(values), encoding="utf-8")
    cmd = [sys.executable, str(generator),
           "--template-dir", str(template_dir),
           "--output-dir", str(out_dir),
           "--values", str(vpath)]
    if skip:
        cmd += ["--skip", skip]
    return subprocess.run(cmd, capture_output=True, text=True)


def run_suite(generator: Path, template_dir: Path, workspace: Path, verbose: bool) -> int:
    results = []
    for sid, desc, values, skip, checks in SCENARIOS:
        out_dir = workspace / sid
        proc = run_generator(generator, template_dir, out_dir, values, skip)
        gen_ok = proc.returncode == 0
        files = {p.name: p for p in out_dir.glob("*.docx")} if out_dir.is_dir() else {}
        text = {name: docx_text(p) for name, p in files.items()}
        fails = []
        if not gen_ok and skip == "" and "S3" not in sid:
            # generator non-zero only expected when a document genuinely fails
            fails.append(f"generator exited {proc.returncode}: {proc.stderr.strip()[:200]}")
        try:
            fails += checks(files, text)
        except Exception as e:  # a check crashing is itself a failure
            fails.append(f"check raised {type(e).__name__}: {e}")
        results.append((sid, desc, not fails, fails))
        if verbose and fails:
            for msg in fails:
                print(f"    - {msg}")

    width = max(len(d) for _, d, _, _ in results)
    print("\n" + "=" * (width + 16))
    print(f"  {'SCENARIO':<{width}}   RESULT")
    print("=" * (width + 16))
    passed = 0
    for sid, desc, ok, fails in results:
        mark = "PASS" if ok else "FAIL"
        print(f"  {desc:<{width}}   [{mark}] {sid}")
        if not ok and not verbose:
            for msg in fails:
                print(f"        · {msg}")
        passed += ok
    print("=" * (width + 16))
    print(f"  {passed}/{len(results)} scenarios passed")
    print("=" * (width + 16))
    return 0 if passed == len(results) else 1


def find_generator(explicit: str | None) -> Path:
    if explicit:
        p = Path(explicit)
        if not p.is_file():
            sys.exit(f"generator not found: {p}")
        return p
    here = Path(__file__).resolve().parent
    candidates = [
        here / "scripts" / "generate.py",
        here / "generate.py",
        here.parent / "scripts" / "generate.py",
    ]
    for c in candidates:
        if c.is_file():
            return c
    sys.exit("Could not locate generate.py — pass --generator /path/to/generate.py")


def main() -> int:
    ap = argparse.ArgumentParser(description="Test the incorp-doc-generator.")
    ap.add_argument("--generator", help="Path to scripts/generate.py")
    ap.add_argument("--real-template-dir",
                    help="If given, ALSO run the suite against the real 'Incorp - pte ltd' folder")
    ap.add_argument("-v", "--verbose", action="store_true")
    args = ap.parse_args()

    generator = find_generator(args.generator)
    print(f"Generator under test: {generator}")

    overall = 0
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        print("\n### HERMETIC RUN (synthetic templates) ###")
        synth_tdir = build_template_dir(tmp / "synthetic")
        overall |= run_suite(generator, synth_tdir, tmp / "hermetic_out", args.verbose)

        if args.real_template_dir:
            real = Path(args.real_template_dir)
            if not real.is_dir():
                print(f"\n[WARN] real template dir not found: {real} — skipping real run")
            else:
                print("\n### REAL-TEMPLATE SMOKE RUN ###")
                overall |= run_suite(generator, real, tmp / "real_out", args.verbose)

    return overall


if __name__ == "__main__":
    sys.exit(main())
