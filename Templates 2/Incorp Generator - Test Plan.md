# Incorporation Generator — Scenario Analysis & Test Plan

_Prepared 14 Aug 2026 for the Assembly Works incorp-doc-generator._

## What the generator actually does

`scripts/generate.py` builds the signing pack by mail-merging the **per-document
Word templates** in the corpsec template folder:

`C:\Users\Assem\assemblyworks.co\AW Corpsec - Documents\0. Template\Template\Incorp - pte ltd`

It reads a JSON of field values, substitutes Word `MERGEFIELD`s (and does a
targeted cross-run text-replace for Form 45B, which has hardcoded secretary
details), and writes documents numbered `01`–`08` in signing order.

> **Architectural note.** The generator does **not** read
> `AW Master Incorp Template Pack.docx`; the master pack is the "reference of
> record" only. The generator emits a flat, streamlined set of per-document
> files and never produced the ROND/RONS nominee-notices, cover, index, or
> appendix — so the master-pack section removals were already reflected.
>
> **RORC reconciliation (done, Aug 2026).** The one real content gap — the RORC
> — is now closed. The generator's RORC document is the ACRA-style
> **"Notice to a New Registrable Controller"**
> (`aw-notice-new-registrable-controller.docx`), authored with literal
> `«marker»` fields. `generate.py` now fills those markers (in addition to
> MERGEFIELDs) and derives `Controller_Name` (defaults to the shareholder — the
> >25% beneficial owner — falling back to the director) and `Notice_Date` (blank
> fill-in unless supplied). Verified end-to-end against the real templates: the
> full 8-document pack builds and the RORC output carries the merged
> controller/company/secretary with no leftover markers or sample data.

## The incorporation scenarios

| # | Scenario | Trigger | Expected generator behaviour |
|---|---|---|---|
| S1 | Standard local | Director = Shareholder, NRIC, nominee = Loo (default) | 8 docs, all fields merged |
| S2 | Foreign director + nominee | Foreign director (Passport) + nominee director set | 8 docs; nominee satisfies the local-director rule |
| S3 | No nominee | `Nominee_Director_Name` blank | 7 docs — `08 Nominee Director Agreement` skipped |
| S4 | Two directors | `Director_Name = "A / B"` | `01a` + `01b` Form 45; other docs read "A and B" |
| S5 | Three directors | `Director_Name = "A / B / C"` | `01a/01b/01c`; other docs read "A, B, and C" |
| S6 | Corporate shareholder | Shareholder is a company, `Pass_Type = UEN` | Company name flows into the resolutions |
| S7 | Alternate secretary | `Secretary_Name = "YEO SHINING"` | Form 45B swaps name **and** NRIC (`S9117160J`) |
| S8 | Unknown secretary | Secretary not in the directory | Form 45B swaps the name only; NRIC/address left as template default (fill by hand) |
| S9 | Selective skip | `--skip engagement,form45b` | Those two documents are not produced |
| S10 | Company-name propagation | Any company name | Form 45B "Name of Company" line updated away from the template's `VITAQI PTE. LTD.` |
| S11 | Multiple shareholders, no holdings | `Shareholder_Name = "A / B"` | can't apply >25% test → notice for all (`06a`, `06b`) + warning |
| S12 | Holdings gate (70/20/10) | `Shareholder_Shares = "70 / 20 / 10"` | only the 70% holder gets a notice; the others none |
| S13 | Four equal 25% holders | `Shareholder_Shares = "25/25/25/25"` | none exceeds 25% → **no** RORC notice generated |
| S14 | Two controllers (60/40) | `Shareholder_Shares = "60 / 40"` | both exceed 25% → one notice each (`06a`, `06b`) |

### Local-resident-director rule
Singapore requires at least one local-resident (NRIC/FIN) director. This is
enforced **upstream** (intake form / skill guidance), not inside `generate.py` —
the script will still generate for a foreign-only director with no nominee. S2
covers the normal path (nominee satisfies the rule).

### Supported multi-entity handling
- **Multiple directors** — `/` split; one Form 45 per director (`01a`, `01b`, …).
- **Multiple shareholders** — `/` split; all appear on the resolutions (joined).
  The **RORC notice is generated only for registrable controllers (>25% owners)**,
  driven by `Shareholder_Shares` (a `/`-separated list of holdings — share counts
  or percentages). One controller → `06 - RORC Notice`; several → `06a`, `06b`, …;
  none over 25% → no notice. If holdings are omitted for a multi-shareholder pack,
  a notice is emitted for every shareholder with a `[WARN]`. Directors and
  shareholders split independently.

### Documented limitations (tested as current behaviour, not bugs)
- **Underline placeholders** (`______________`) are passed through literally;
  stripping them is the caller's job.
- **Control-based controllers** (registrable by significant *control* rather than
  >25% shareholding — e.g. a right to appoint directors) are not auto-detected;
  add those notices manually if applicable.

## The test harness — `test_generator.py`

Hermetic by default: it builds synthetic `.docx` templates (same filenames and
`MERGEFIELD`s as the real ones) in a temp folder, runs the real `generate.py`
across all ten scenarios, and asserts on the output (document counts, filenames,
merged values, no surviving `«placeholders»`, secretary/company text-replace).
It needs no access to the real template folder, so it runs anywhere.

```bash
# hermetic run (default) — locates generate.py next to the script or via --generator
python3 test_generator.py --generator /path/to/scripts/generate.py

# verbose per-assertion detail
python3 test_generator.py -v

# ALSO smoke-test the real per-document templates
python3 test_generator.py --real-template-dir "…/Incorp - pte ltd"
```

Exit code is `0` when all scenarios pass, `1` otherwise — suitable for CI or a
pre-release check. The harness is self-verifying: a deliberately broken
generator (e.g. one that never skips the nominee doc) makes S3 fail, so a green
run is meaningful rather than vacuous.

_Last hermetic run against the current generator: **10/10 passed**._
