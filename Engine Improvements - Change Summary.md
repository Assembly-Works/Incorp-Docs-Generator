# Incorp Docs Generator — Engine Improvements (Change Summary)

**Date:** 19 July 2026
**Scope:** `engine/` — both the Pte Ltd flow (`generate_all.py`) and the Sole Proprietorship flow (`generate_sp.py`).
**Backup:** the untouched original engine is copied to `engine_backup_pre-improve 2026-07-19/` so you can diff or roll back.

All changes are **additive and non-destructive** — no legal template was edited, and the existing document set, pack-reference system, cover sheet and registers are unchanged. Both sample packs regenerate identically (10 docs for ACME PTE. LTD., 2 for NATURAL GENIUS ACADEMY) with a clean integrity scan.

---

## What changed

### 1. Merge engine now coerces every value (fixes audit finding C3)
`merge_engine.format_value()` existed but was never called, so a numeric value from Excel (capital, share counts) would crash the merge with `Argument must be bytes or unicode, got 'int'` and emit a partial pack. It is now wired into both the simple-field and complex-field replacement paths. Ints, floats and dates are coerced to strings automatically (dates render as `30 April 2027`).

*Verified:* passing `1000` (int) and a `date` object both merge cleanly.

### 2. Post-merge integrity scan (addresses audit finding C2)
New `merge_engine.find_unresolved_placeholders()` scans each finished `.docx` (body, headers, footers) for leftover chevron markers like `«Owner_Name»` — the tell-tale of a field that was inserted in Word but never populated. Both generators now run this scan after building the pack and print either:

```
Integrity scan: no unresolved merge placeholders.
```

or a per-file `[WARN]` list, and record it in the result JSON under `unresolved_placeholders`. It is a **report, not a hard fail**, so it never blocks a legitimate run.

*Limitation:* it catches unfilled `«chevron»` fields, not gaps that render as blank underscores (see "Known issues" below).

### 3. New spreadsheet-driven runner — `engine/run_from_sheet.py` (fixes audit finding C1)
Previously the generators only accepted a hand-built JSON intake, which had drifted from the live spreadsheet schema. The new runner reads a record **straight from the intake spreadsheet**, builds the JSON the generator expects, validates it, and dispatches to the right generator.

```bash
# see what's in each sheet
python3 run_from_sheet.py --entity pte --list
python3 run_from_sheet.py --entity sp  --list

# generate a Pte Ltd pack for a named company
python3 run_from_sheet.py --entity pte --company "ACME PTE. LTD." --output-root "../Generated"

# generate a Sole Prop pack by 1-based row, with dates
python3 run_from_sheet.py --entity sp --row 1 --reg-date 2026-07-19 --letter-date "19 July 2026"

# preview the intake JSON without generating anything
python3 run_from_sheet.py --entity pte --company "ACME PTE. LTD." --dry-run
```

It handles the real-world quirks of the current sheets:

- **Share capital** — the Pte Ltd sheet has no capital columns, so it defaults to `SGD 1,000 / 1,000 ordinary shares` (override with `--paid-up-amount` / `--total-shares`) and prints a clear notice.
- **Single-owner companies** — if there is no `Shareholder_Name`, it assumes shareholder = first director and says so.
- **Auto pass-type detection** — NRIC / FIN / Passport / UEN inferred from the ID pattern.
- **SP address guard** — if the SP sheet's address cell is blank or (as in row 1) accidentally holds the SSIC description, it falls back to the AW registered address and warns.
- **Blank-field notices** — flags blank owner nationality/address/contact/email so you know the document will have a gap.

### Validation added
- **Pte Ltd:** requires company name + at least one director; warns if SSIC is blank; warns if there is no Singapore-resident director (NRIC/FIN) and no nominee (ACRA local-director rule).
- **Sole Prop:** requires company name, owner name and owner ID.

---

## Verified
- Both sample packs regenerate end-to-end from the spreadsheet via `run_from_sheet.py`.
- Integrity scan clean on all 12 generated documents.
- No stale/other-client data found in the merged output (checked for `VITAQI`, `47213`, `Red Dot`, `RESOLUTE`, etc.).
- Unit tests pass for numeric coercion, date coercion and chevron detection.

---

## Known issues NOT changed (need your decision — they touch the legal templates)

These are pre-existing and were **not** introduced by this work. Fixing them means editing the Word templates / adding merge fields, which I did not do without your sign-off:

1. **First Directors' Meeting Resolutions (doc 04) omits the company name** — the template refers only to "the Company" and never renders `ACME PTE. LTD.`.
2. **Secretary name is blank** in doc 04 ("…, having consented to act, be and is hereby appointed as the Secretary…").
3. **First FYE date and recurring FYE render as blank `______________`** in doc 04 (audit finding H3) — the carefully computed FYE never reaches the document because the template uses plain underscores, not a merge field.

Because these render as blanks/underscores rather than `«chevrons»`, the new integrity scan does not flag them. If you'd like, I can add these as proper merge fields in the templates (or extend the scan to flag blank-underscore runs in resolution docs) — just say the word.


---

## Update — Automatic RORC detection (19 July 2026)

Registrable controllers are now **auto-detected** and never entered manually. Per the AW rule, a registrable controller is any **shareholder holding 25% or more** of the shares (boundary inclusive).

- `engine/generate_all.py` — new `derive_controllers()` computes controllers from the shareholder list (`shares / total_shares ≥ 0.25`), pulling nationality from the matching director. It runs on every generation, overriding any manual controller data.
- `engine/run_from_sheet.py` — no longer builds controllers from the sheet's `Controller_*` columns; leaves it to the engine. Also now normalises spreadsheet date cells (`2026-05-18 00:00:00` → `2026-05-18`) so the incorporation date and "date became controller" populate correctly.
- `Incorporation Intake Form.html` — the manual "Registrable controllers" section is replaced by a live, read-only preview that lists the ≥25% shareholders; generation derives controllers the same way.

**Verified:** a mixed-holding test (30% / 25% / 20% / 25%) produced exactly three controllers — the 20% holder was correctly excluded and the two 25% holders included.
