# Incorporation Document Generator — Audit Report

**Date:** 19 June 2026
**Scope:** The bundled `incorp-doc-generator` skill — `SKILL.md`, `scripts/generate.py`, `scripts/merge_engine.py`, and the three reference files — tested against the real per-document templates in `Templates/pack/` and the live intake spreadsheet `Data - Pte Ltd Incorp.xlsx`.
**Method:** Static code/doc review, then 12 input scenarios run through `generate.py` against the actual `.docx` templates, with rendered output inspected field-by-field.

---

## Verdict

The generator is **solid for the happy path it was originally built for** (single or multi-director, all values supplied as strings using the legacy field names) and several edge cases are handled gracefully. But it has **drifted badly out of sync with the rest of the workflow around it**. The live intake spreadsheet, the unified master template, and the codified house rules have all moved to a new schema and document set that `generate.py` does not implement. The most serious consequence is that a pasted row from the current spreadsheet produces documents that look complete but silently contain another client's leftover sample data.

Three issues are severe enough to block trusting the output without manual review; the rest are correctness and maintainability risks.

---

## What works (verified)

| Scenario | Result |
|---|---|
| Single director, all-string values, nominee | Clean 8-doc pack; capital, SSIC, FYE, address all populate correctly |
| 2 directors via `/` | Correct `01a`/`01b` Form 45s; body docs read "CHENG WENJING and XU BING" |
| 3 directors via `/` | Correct `01a`/`01b`/`01c`; body docs read "ALICE TAN, BOB LEE, and CAROL NG" |
| Nominee name blank | Nominee Director Agreement correctly skipped |
| `--skip form45b,engagement` | Correctly omits the two named docs |
| Known secretary (YEO SHINING) | Form 45B name + NRIC + address all swapped correctly |
| Trailing slash / empty director segment | Filtered gracefully, no crash |
| Missing `Company_Name` | Clean error, exits 1 |
| Filename sanitization | Trailing dot/illegal chars stripped correctly |

The Form 45B cross-run text-replacement engine and the multi-director split are genuinely well-built.

---

## Critical findings

### C1 — The live spreadsheet schema no longer matches the generator
`Data - Pte Ltd Incorp.xlsx` now uses the **unified** schema: `Pack_Ref`, `SSIC_Primary`, `Financial_Year_End_DDMMM`, `Registered_Office_Address`, `First_FYE_Date`, `Director_Name_List`, `Nominee_Required`, `Controller_Name`, `Authorised_Person_*`, `Nominee_Shareholder_*`, etc. It has **no** `Paid_Up_Capital_Amt`, `Ordinary_Shares_Alloted`, `Preference_Shares_Alloted`, `SSIC_Code`, `FYE_day_and_month`, or `Registered_Address` columns.

But `generate.py` and the per-document templates consume those **legacy** names. The SKILL.md tab-separated paste order is also the legacy 21-column order, which no longer matches the spreadsheet's 43 columns. **A row pasted from the current spreadsheet will not map onto the fields the templates expect.**

### C2 — Unmatched fields silently render the *previous client's* data (most dangerous)
When a MERGEFIELD is not present in the values dict, the merge engine leaves the template's **cached result text** untouched — it does not blank it, flag it, or error. Combined with C1, feeding unified-schema field names produced a First Director's Resolution showing:

- SSIC "**47213 — RETAIL SALE OF CONFECTIONERY AND BAKERY**" (leftover template sample, not the `70201` supplied)
- "the paid up capital of the Company be **SGD 1.00**" (leftover sample)
- registered office and FYE showing stale/blank placeholders

The document looks finished and plausible but is **wrong**. There is no leftover-field detection and no warning. This is the highest-risk behaviour in the system.

### C3 — Numeric inputs crash 3 of 8 documents and emit a partial pack
`merge_engine.format_value()` exists to coerce ints/floats/dates to strings but is **never called** — it is dead code. When a value is numeric (as Excel commonly yields for capital and share counts), lxml's `.text =` assignment raises `Argument must be bytes or unicode, got 'int'`. In testing, the three resolution documents failed, the pack came out with only 4 of 8 files, and the script exited 1 — easy to miss if output isn't read carefully.

---

## High-severity findings

### H1 — The generator contradicts its own codified house rules
SKILL.md states the incorporation pack **excludes all share-allotment language** (subscriber shares are recorded by ACRA via the Constitution) and lists doc order A–H: Engagement Letter, Form 45, Form 45B, NDA, First Directors' Resolution, RORC, ROND, RONS. The running `generate.py` instead emits the legacy set — including **Director Reso** and **Member Reso**, plus a First Director's Meeting Resolutions — all of which contain paid-up-capital and shares-allotted clauses. The ROND/RONS notices are not emitted at all (SKILL.md acknowledges this). The bundled "source of record" master template (`assets/AW Master Incorp Template Pack.docx`) is never read by the script.

### H2 — The `Pack_Ref` system is entirely unimplemented in the script
SKILL.md mandates a unique pack reference on the cover page, every section title block, and every footer. `generate.py` produces no cover sheet, no refs, and no footers. The sample outputs under `Generated/_samples/` (which *do* have cover sheets and `AW-2026-xxxx` numbering, share certificates, and three registers) were clearly produced by a different/newer generator — confirming the shipped script has drifted from the intended output.

### H3 — Computed First FYE never reaches a document
`FYE_first` (and `Date_of_Resolution`) are documented, collected, and emphasized in the AW FYE house rule, but appear in **zero** templates. Only `FYE_day_and_month` is consumed (in the First Director's Meeting Resolutions), and the recurring-FYE clause there rendered as a blank `______________` placeholder in testing. The carefully-computed first FYE date is effectively discarded.

### H4 — Unknown secretary keeps Loo Yun Haw's NRIC silently
For a secretary not in the directory, Form 45B swaps the **name** but leaves NRIC `S8809748C` and the address as Loo's. The result is a consent form bearing one person's name and another's NRIC. This is documented as expected behaviour, but it is a data-integrity hazard, not just a limitation.

---

## Medium-severity findings

- **M1 — Only `Company_Name` is enforced as required.** Empty or whitespace `Director_Name`/`Shareholder_Name` pass silently and produce documents with blanks, despite being marked required in SKILL.md.
- **M2 — Local-director rule is not enforced in code.** SKILL.md describes the validation; the script performs none. A foreign-only director with no nominee generates without warning.
- **M3 — Multi-shareholder and corporate-shareholder cases are unhandled in code** (documented). No `/` split on `Shareholder_Name`.
- **M4 — Partial failures leave an incomplete pack with no rollback,** and per-document `[ERR]` lines print to stderr ahead of the stdout header, so failures interleave confusingly in logs.
- **M5 — Fragile against "dirty" merge fields:** the complex-field path only substitutes when a cached `separate` node exists. A field freshly inserted in Word but never calculated would not be replaced.

---

## Recommended fixes (priority order)

1. **Wire `format_value()` into the merge engine** so every value is coerced to a string before assignment (fixes C3 immediately — small, isolated change).
2. **Add a leftover-field guard:** after merging, scan the output for any unresolved MERGEFIELD / `«…»` markers and for fields supplied but unmatched; fail loudly or report them rather than shipping stale cached data (fixes C2).
3. **Reconcile the schema:** either (a) update `generate.py` + templates to the unified field names and the live spreadsheet, or (b) add an explicit mapping layer (`SSIC_Primary`→`SSIC_Code`, `Financial_Year_End_DDMMM`→`FYE_day_and_month`, `Registered_Office_Address`→`Registered_Address`, etc.). Update the SKILL.md paste-order to the current 43-column layout (fixes C1).
4. **Decide the canonical document set** and make code, templates, master template, and SKILL.md agree — including whether Director/Member Reso stay, and whether share-allotment clauses are stripped per the house rules (fixes H1).
5. **Implement (or remove the promise of) `Pack_Ref`, the cover sheet, and ROND/RONS notices** so the shipped script matches the documented/intended output and the `_samples` (fixes H2).
6. **Add required-field and local-director validation** in `generate.py`, and make unknown-secretary either error or clearly flag the NRIC gap (fixes H3, H4, M1, M2).

---

## Test artifacts
All scenario inputs and rendered outputs are in the session scratch folder under `outputs/audit/` (`out_S1_baseline` … `out_unified`). They can be regenerated by re-running `generate.py` against `Templates/pack/` with the JSON inputs listed above.
