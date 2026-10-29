#!/usr/bin/env python3
"""Smoke test for the master-pack incorporation generator.

Runs the real generate.py against the bundled AW Master Incorp Template Pack for
several scenarios and asserts the grouped output is correct.

  python3 test_pack_generator.py --master "AW Master Incorp Template Pack.docx" \
                                 --generator scripts/generate.py
"""
from __future__ import annotations
import argparse, json, re, subprocess, sys, tempfile, zipfile, glob, os
from pathlib import Path


def doc_text(path):
    x = zipfile.ZipFile(path).read("word/document.xml").decode()
    return "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", x, re.S))


def run(gen, master, values, outdir):
    outdir.mkdir(parents=True, exist_ok=True)
    vp = outdir / "v.json"; vp.write_text(json.dumps(values), encoding="utf-8")
    p = subprocess.run([sys.executable, str(gen), "--master", str(master),
                        "--output-dir", str(outdir), "--values", str(vp)],
                       capture_output=True, text=True)
    files = {os.path.basename(f): f for f in glob.glob(str(outdir / "*.docx"))}
    return p, files


BASE = {
    "Company_Name": "ACME PTE. LTD.", "Company_UEN": "202512345A",
    "Company_Reg_Date": "18 May 2026", "Registered_Office_Address": "2 Havelock Road, Singapore 059763",
    "Engagement_Date": "10 May 2026", "First_FYE_Date": "30 April 2027",
    "Financial_Year_End_DDMMM": "30 April", "SSIC_Primary": "70201",
    "SSIC_Primary_Desc": "MANAGEMENT CONSULTANCY SERVICES", "Secretary_Name": "LOO YUN HAW, JONATHAN",
    "Director_Name": "TAN AH KOW", "Director_NRIC": "S1234567A",
    "Shareholder_Name": "TAN AH KOW",
    "Paid_Up_Capital_Currency": "SGD", "Paid_Up_Capital_Amount": "1000",
    "Ordinary_Shares_Allotted": "1000", "Preference_Shares_Allotted": "Nil",
}


def v(**kw):
    d = dict(BASE); d.update(kw); return d


def check(name, cond, fails):
    if not cond:
        fails.append(name)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--master", required=True)
    ap.add_argument("--generator", required=True)
    a = ap.parse_args()
    gen, master = Path(a.generator), Path(a.master)
    results = []

    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)

        # T1: single director + nominee -> 6 files incl. nominee
        p, f = run(gen, master, v(Nominee_Director_Name="LOO YUN HAW, JONATHAN"), tmp / "t1")
        fails = []
        check("exit0", p.returncode == 0, fails)
        for needle in ["01 - Engagement", "02 - Form 45 ", "03 - Form 45B", "04 - Nominee",
                       "05 - First Directors", "06 - Director's Resolution", "07 - Member's Resolution", "08 - RORC Notices"]:
            check(f"present:{needle}", any(needle in n for n in f), fails)
        rorc = next((p2 for n, p2 in f.items() if "08 - RORC" in n), None)
        check("rorc controller=shareholder", rorc and "TAN AH KOW" in doc_text(rorc), fails)
        results.append(("T1 single director + nominee", fails))

        # T2: no nominee -> nominee file absent
        p, f = run(gen, master, v(), tmp / "t2")
        fails = []
        check("exit0", p.returncode == 0, fails)
        check("no nominee file", not any("Nominee" in n for n in f), fails)
        results.append(("T2 no nominee", fails))

        # T3: two directors -> 02a/02b
        p, f = run(gen, master, v(Director_Name="CHENG WENJING / XU BING",
                                  Director_NRIC="S2/G3"), tmp / "t3")
        fails = []
        check("exit0", p.returncode == 0, fails)
        check("02a present", any("02a - Form 45" in n for n in f), fails)
        check("02b present", any("02b - Form 45" in n for n in f), fails)
        f45a = next((p2 for n, p2 in f.items() if "02a - Form 45" in n), None)
        check("02a has CHENG", f45a and "CHENG WENJING" in doc_text(f45a), fails)
        check("02a not XU", f45a and "XU BING" not in doc_text(f45a), fails)
        results.append(("T3 two directors -> 02a/02b", fails))

        # T4: shareholders gated 60/25/15 -> only 60% in RORC (single notice)
        p, f = run(gen, master, v(Shareholder_Name="ALPHA / BETA / GAMMA",
                                  Shareholder_Shares="60 / 25 / 15"), tmp / "t4")
        fails = []
        check("exit0", p.returncode == 0, fails)
        rorc = next((p2 for n, p2 in f.items() if "08 - RORC" in n), None)
        t = doc_text(rorc) if rorc else ""
        check("ALPHA in rorc", "ALPHA" in t, fails)
        check("BETA excluded (25%)", "BETA" not in t, fails)
        check("GAMMA excluded (15%)", "GAMMA" not in t, fails)
        results.append(("T4 gate 60/25/15 -> only ALPHA", fails))

        # T5: two controllers 60/40 -> combined RORC contains both
        p, f = run(gen, master, v(Shareholder_Name="ALPHA / BETA", Shareholder_Shares="60 / 40"),
                   tmp / "t5")
        fails = []
        check("exit0", p.returncode == 0, fails)
        rorc = next((p2 for n, p2 in f.items() if "08 - RORC" in n), None)
        t = doc_text(rorc) if rorc else ""
        check("both controllers in one RORC file", ("ALPHA" in t and "BETA" in t), fails)
        check("single combined RORC file", sum("08 - RORC" in n for n in f) == 1, fails)
        results.append(("T5 two controllers combined", fails))

    width = max(len(n) for n, _ in results)
    print("=" * (width + 12))
    passed = 0
    for name, fails in results:
        ok = not fails
        passed += ok
        print(f"  {name:<{width}}  [{'PASS' if ok else 'FAIL'}]")
        for x in fails:
            print(f"      · {x}")
    print("=" * (width + 12))
    print(f"  {passed}/{len(results)} passed")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
