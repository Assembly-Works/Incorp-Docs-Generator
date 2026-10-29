# Incorp Docs Generator — Architecture

How the system is put together, why it's built this way, and what to be careful about when
changing it.

*Written for whoever picks this up next — including Claude in a future session. Plain language
where possible; the exact file and function names are here so nothing has to be guessed at.*

*Current as at 25 August 2026.*

---

## 1. The shape of it in one paragraph

There is **one Word file that is the source of truth** — `AW Master Incorp Template Pack.docx`.
It contains all eight documents of the Pte Ltd pack, one per Word section, labelled A to H. Two
separate engines split that pack into its eight sections, fill in the client's details, and write
out the finished documents. One engine runs in the browser (the intake form); the other runs in
Python (the Claude skill). They are deliberately built to produce **byte-for-byte identical
output**, and that equivalence has to be re-verified every time either side changes.

```
                    AW Master Incorp Template Pack.docx
                        (sections A–H, one source of truth)
                                      │
                    ┌─────────────────┴─────────────────┐
                    │                                   │
        split into A–H sections              split into A–H sections
                    │                                   │
   ┌────────────────▼────────────────┐   ┌──────────────▼──────────────┐
   │  Incorporation Intake Form.html │   │  incorp-doc-generator skill │
   │  (browser, JavaScript, offline) │   │  (Python, run by Claude)    │
   │  sections embedded as base64    │   │  scripts/split_pack.py      │
   └────────────────┬────────────────┘   └──────────────┬──────────────┘
                    │                                   │
        documents 01–08 + 09–12               documents 01–08 only
        (share certs, 3 registers)
```

---

## 2. The source of truth

`Client Documents by Stage\AW Master Incorp Template Pack.docx`

One Word document. Each of the eight pack documents is its own **Word section** (`sectPr`),
carrying its own headers, footers, numbering and styles. Sections are labelled by a leading
`SECTION A` … `SECTION H` paragraph, which is stripped when the section is cut out.

| Letter | Document | Output number |
|---|---|---|
| A | Engagement Letter | 01 |
| B | Form 45 — Consent to act as Director | 02 |
| C | Form 45B — Consent to act as Secretary | 03 |
| D | Nominee Director Agreement | 04 |
| E | First Directors' Resolution | 05 |
| F | RORC Notice | 08 |
| G | Director's Resolution | 06 |
| H | Member's Resolution | 07 |

Note that **F is emitted as 08** — the RORC notices come last in the output even though the
section sits sixth in the pack. That mapping lives in `SECTION_META` in `split_pack.py` and in
the `PACK` array in the intake form; both must agree.

**Everything else is derived from this file.** The eight standalone `Client Documents by Stage\<stage>\A - … .docx`
through `H - … .docx` are cut from it, and the intake form embeds the same eight sections. Edit
the master pack, then re-derive. Never edit a derived file directly — it will be overwritten and
the two engines will drift apart.

### Field markers

Templates use literal guillemet markers typed as plain text: `«Company_Name»`, `«Director_Name»`,
and so on. Not Word MERGEFIELDs. This was a deliberate move: a MERGEFIELD keeps a *cached result*
that survives an unfilled merge, which is how the June 2026 audit found packs rendering the
previous client's SSIC code and share capital. A literal marker either gets replaced or is
visibly wrong.

The complete dictionary is in the skill at `references/unified_merge_fields.md`. Added
25 August 2026: `«Constitution_Resolution»` (item 1 of section E — Model or customised),
`«Officer_Appointment_Statement»` (item 7 of section E — Managing Director / CEO), and
`«Share_Class»` / `«Shares_Allotted»`, which replaced `«Ordinary_Shares_Allotted»` and
`«Preference_Shares_Allotted»` in the allottee tables of sections G and H so that any number of
share classes can be expressed. Added 26 August 2026: `«Officer_Appointment_Heading»` (item 7's
heading, so it names the offices actually being filled) and the RORC notice's particulars —
`«RC_*»` for the individual table 1(a) and `«RCE_*»` for the legal-entity table 1(b). Those two
prefixes are **excluded from the blank-lines report**: they belong to the addressee, and the table
that does not apply to them is blank by design.

---

## 3. Engine A — the intake form (browser)

`Incorporation Intake Form.html` — one self-contained file, roughly 500 KB, no server, no
network. Opens from the local disk.

**How the templates get in.** The eight master-pack sections are base64-encoded into a
`window.TEMPLATES = {...}` object, keyed by section filename (`A - Engagement Letter.docx` …
`H - Member's Resolution.docx`), plus `Share Certificate Template Data.docx`. The two SP
templates are added on a **separate** `Object.assign(window.TEMPLATES, …)` line — keep that line
separate when re-syncing, or the SP flow breaks.

**Key functions**

| Function | Job |
|---|---|
| `collect()` / `collectSP()` | Read the whole form into a data object |
| `deriveControllers()` | Work out registrable controllers — shareholding **≥ 25%** |
| `computeFYE()` | Financial-year-end from the incorporation date |
| `withBlanks()` | Find every marker with no value and turn it into an underline; report the names |
| `mergeDocx()` | The merge itself — mirrors the Python `merge_engine.py` |
| `expandAllottees()` / `allotteeRows()` | Clone the share-table row once per **holding** — name, class, share count, consideration |
| `capitalCurrencyLabel()` | What the consideration column header says: the single currency, or "as stated" when they are mixed |
| `expandSignatories()` | Clone the signature block once per signatory |
| `dropOfficerAppointments()` | Delete item 7 of the First Directors' Resolution when nobody holds MD or CEO |
| `secretaryDetails()` | Resolve the secretary — keyed-in particulars beat the directory, never the reverse |
| `syncCapital()` / `capitalByCurrency()` | Total paid-up capital, summed per currency from the shareholder rows |
| `allotmentCheck()` / `renderAllotmentCheck()` | Shareholder shares and paid-up capital against the section 1 totals — over-allotment blocks generation, under-allotment warns |
| `buildConfirmation()` / `kvTable()` | Author document 00, the client's confirmation of particulars |
| `tidyPunctuation()` | Collapse `PTE. LTD..` back to `PTE. LTD.` |
| `generatePack()` / `generateSPPack()` | Orchestrate a full run |
| `buildRORC()` / `buildROND()` / `buildRONS()` | Author the three registers from scratch |
| `classOf()` / `officerList()` / `directorList()` | Read the repeating blocks — class dropdown plus its free-text box, officers, directors and their MD/CEO ticks |
| `snapshot()` / `restore()` / `hookUp()` | The saved-intakes history |

**Output.** Either straight into a folder you pick (`showDirectoryPicker`, Chromium browsers
only) or as a zip via JSZip. Zip entries are written with `unixPermissions: 0o644,
dosPermissions: 0, platform: "UNIX"` specifically so nothing extracts carrying a read-only bit.

**Saved intakes.** `localStorage` key `aw_intake_history`, up to 60 entries, keyed by
`entity|business-name`. A debounced 700 ms snapshot fires on real `input`/`change` events *and*
through a wrapper around the internal `up()` function — programmatic changes (Load sample, adding
a row, "same as director") don't fire input events, so the `up()` hook is what catches them.
**If that hook is ever removed, data is lost silently.** Browser-local by design; Joey declined
export/import and a shared file.

A separate `localStorage` key `aw_incorp_counter` drives the pack reference used to name the
downloaded zip.

---

## 4. Engine B — the Claude skill (Python)

Packaged as `incorp-doc-generator (<label> <date>).skill`. Layout:

```
incorp-doc-generator/
  SKILL.md                    when to trigger, inputs, house rules, reporting format
  assets/
    AW Master Incorp Template Pack.docx     ← bundled copy of the source of truth
    SP-A - Engagement Letter.docx
    SP-B - Sole Proprietorship Information Form.docx
    pack/                                   legacy per-document templates (unused)
    Data - Pte Ltd Incorp v2.xlsx, SP Incorp Data.xlsx
  scripts/
    split_pack.py      cut the master pack into A–H sections
    generate.py        the current Pte Ltd engine — master-pack driven
    merge_engine.py    the low-level docx merge
    generate_sp.py     the SP engine
    build_sp.py        re-author the two SP templates in the Pte house style
    generate_all.py    legacy full-pack engine (cover sheet, registers, share certs)
    registers.py       statutory registers, authored from scratch
    run_from_sheet.py  legacy spreadsheet-driven runner
    build_template.js / build_plan.js   rebuild the master pack and the plan from scratch
  references/
    unified_merge_fields.md, field_mappings.md, directories.md
```

**`generate.py` is the current engine.** It splits the bundled master pack, merges each section,
and writes documents 01–08. Invocation:

```bash
python3 scripts/generate.py \
  --master "assets/AW Master Incorp Template Pack.docx" \
  --output-dir "/path/Generated/<Company>" \
  --values /tmp/client.json
```

It prints a `RESULT_JSON` line carrying the documents written, the directors, the controllers,
any `unfilled_markers` and the `blank_lines` per document.

**`generate_all.py`, `run_from_sheet.py` and `registers.py` are the older engine**, from before
the master pack drove generation. They still work and they're the only Python path that produces
registers and share certificates, but they use the legacy per-document templates and a pack-ref
footer system that the house rules have since removed. Treat them as history unless someone
deliberately revives them.

**Multi-entity convention.** `Director_Name`, `Director_NRIC`, `Director_Address` and
`Director_Nationality` are `/`-separated, positionally aligned lists. Two directors means one
Form 45 each (`02a`, `02b`) and a joined name — *"X and Y"* for two, *"X, Y, and Z"* for three or
more — everywhere else. `Shareholder_Name` and `Shareholder_Shares` split the same way.

**Secretary directory.** `SECRETARY_DIRECTORY` in `generate.py` (mirrored as `SECRETARY_DIR` in
the form) holds NRIC, address and nationality for Loo Yun Haw, Jonathan and Yeo Shining. A
secretary not in the directory gets their **name** swapped into Form 45B but keeps the template's
NRIC and address — a consent form bearing one person's name and another's NRIC. Flagged in the
June 2026 audit as H4 and still true.

---

## 5. The sole-proprietorship flow

Entirely separate, and much simpler. No directors, secretary, shares, resolutions, RORC or
nominee — so none of the Pte Ltd machinery applies.

Two documents, from two templates:

| # | Document | Template |
|---|---|---|
| 01 | Engagement Letter — Registered Office Address Services | `SP-A - Engagement Letter.docx` |
| 02 | Sole Proprietorship Information Form | `SP-B - Sole Proprietorship Information Form.docx` |

Generated by `generateSPPack()` in the form and `scripts/generate_sp.py` in the skill.

Both templates were **re-authored on 20 August 2026 by `scripts/build_sp.py`**, which builds them
from the master pack's own Word package. That's why the fonts, colours, heading styles, tables,
header and footer match the Pte Ltd documents exactly. **Re-run `build_sp.py` against the master
pack whenever the house style changes**, or the SP documents drift out of the family.

Fields: `Engagement_Date`, `Company_Name`, `Registered_Business_Address`, `Owner_Name`,
`Owner_Residential_Address`, `Owner_Nationality`, `Owner_Email_Address`, `Owner_Contact_Number`,
`Identification_type_NRICFIN`, `Identification_number`, `SSIC_Number`, `SSIC_Description`.

---

## 6. The house rules, and where they're implemented

Both engines implement each of these identically. If you change one, change the other.

| Rule | Implementation |
|---|---|
| Empty field → `______________`, never a gap, never a visible marker | `merge_section()` / `withBlanks()`, scanning body **and** headers **and** footers |
| Body text justified; headings, header block, centred titles and table cells left alone | merge-time paragraph alignment; the from-scratch registers' `para()` helper defaults to justify |
| No reference numbers anywhere; footers read `<Document>` &#124; `«Company_Name»` &#124; `Page N of M` | `«Pack_Ref»` removed from templates; footer stamp removed; the pack ref only names the zip |
| One allottee row per **holding**, carrying its own class, share count and paid-up amount | `allottee_rows()` / `allotteeRows()` + `expand_allottees()` / `expandAllottees()`. Per-holder amounts win; splitting a company total pro-rata is only the fallback when none is keyed in |
| Each RORC notice fills the particulars table for its own controller type and leaves the other blank | `spec.perController` in `generatePack()`. A corporate controller is one whose shareholder row is marked Corporate — not one whose ID happens to be a UEN |
| Shareholders may not hold more shares, or pay more capital, than section 1 states | `allotmentCheck()`, called by `generatePack()` before any merge. Over is an error and stops generation; under is a note; a currency section 1 does not name is reported as unchecked |
| A conditional block is **deleted**, never left as an underline blank | `dropRegisteredOffice()` for the Engagement Letter's registered-office clauses, `dropOfficerAppointments()` for item 7 of the First Directors' Resolution. Both run before the value merge; a marker inside a doomed block is kept out of the "blank lines" report |
| Nominee signs resolutions only; Engagement Letter names the first non-nominee director | `reso_signatories` in `generate.py`; `resoSigs` in the form |
| Nominee named in the resolution body | `Director_Name_List` = full signatory list for sections E and G |
| Document dates = generation date; ACRA-assigned dates stay blank | `Engagement_Date`, `Nominee_Agreement_Date`, `Notice_Date` |
| `PTE. LTD..` → `PTE. LTD.` | `tidy_punctuation()` / `tidyPunctuation()` |
| Roman-numeral list items use a 480-twip hanging indent | 360 was too narrow — `(vii)` collided with its text |
| Company block lives in the Word **page header** for sections E, G and H | G and H have their own header parts (`header11`, `header12`) so F's header is untouched |
| No bracketed authoring notes reach a client document | Deleted from the master pack. Forms 45 and 45B keep ACRA's own `* Delete where inapplicable.` / `†` notes — instructions to the signer, not drafting notes |
| Forms 45 / 45B reproduce ACRA's prescribed text verbatim | Form 45 version 6 May 2026, Form 45B version 9 June 2025. Regenerated by `tools/update_consent_forms.py`, which rewrites the span from the consent sentence to the date line in every copy and re-embeds B and C into the generator |

**Repetition happens at generation time, not in the template.** A share table keeps a single data
row and a signature block keeps a single paragraph; the engine clones the anchor — a `w:tr`
containing `«Shareholder_Name»`, or a paragraph whose entire text is `«Director_Name»` /
`«Shareholder_Name»`. Don't bake repeated rows into the templates: they'd stop being editable in
Word and the two engines would disagree.

---

## 7. The sync procedure — read this before changing a template

The intake form carries its own copy of the eight sections. **A change to the master pack does
not reach the form until you re-sync it.** Skip this and the form silently keeps producing last
month's document — which is exactly what happened in August 2026, when the form was still
emitting nine legacy templates with `247GAP PTE. LTD.` hardcoded in them and under 20% text
similarity to the rebuilt master pack.

1. Split the pack:
   `python3 scripts/split_pack.py "AW Master Incorp Template Pack.docx" out/` → eight A–H files.
2. Base64-encode each and replace the `window.TEMPLATES = {...}` object on the first ENGINE
   script line in the HTML. **Keep** `Share Certificate Template Data.docx` and **keep** the
   separate `Object.assign` line that adds the SP templates.
3. Re-cut the eight standalone `Client Documents by Stage\<stage>\<A–H> - *.docx` from the same split, so the folder
   never drifts from the pack.
4. **Verify.** Generate from both engines with the same data and diff the paragraph text of
   `document.xml` **plus every header and footer part**. They should be identical
   document-for-document. Headless Chromium with `page.expect_download` drives the button;
   *Load sample* fills a two-director, 70/30-shareholder case. Then convert with LibreOffice
   (`soffice --convert-to pdf`) and `pdftoppm` for a visual check — a stale `«Pack_Ref»` once hid
   in a footer from a body-only text diff.
5. If the house style changed, re-run `build_sp.py` too (§5).
6. Re-package the skill and save it under a new dated filename.

**Committing over a file Word has open fails** with "is open in another application". Write to a
`(updated YYYY-MM-DD)` filename instead and ask for the swap.

---

## 8. Testing

| Harness | What it covers |
|---|---|
| `tools\tests\test_pack_generator.py` | Smoke test: runs the real `generate.py` against the bundled master pack across several scenarios and asserts the grouped output |
| `tools\tests\test_generator.py` | Hermetic scenario suite (S1–S14): builds synthetic templates in a temp folder, runs the real generator, asserts document counts, filenames, merged values, no surviving markers. Needs no access to the real templates. Exit 0 / 1, CI-suitable |
| Parity checks | Browser vs Python, document-for-document, headers and footers included. Last recorded: **28/28** for Pte Ltd, **2/2** for SP |
| History checks | Playwright: fill, close, reopen in the same browser context, `Load`, verify rows and scalars, then generate — output must be unaffected |

**One trap worth restating:** an SP end-to-end script must point at the *current* form file.
Several "SP still works" checks were once run against a stale copy of the HTML and passed
meaninglessly. Check the filename in the test before trusting a green run.

---

## 9. Folder map

Live:

| Path | Role |
|---|---|
| `Incorporation Intake Form.html` | Engine A. The everyday tool |
| `Client Documents by Stage\AW Master Incorp Template Pack.docx` | **Source of truth** |
| `Client Documents by Stage\<stage>\A – H *.docx` | The eight sections, cut from the pack |
| `Client Documents by Stage\Sole proprietorship\SP-A`, `SP-B` | The two SP templates |
| `tools\tests\test_*.py` | Test harnesses |
| `Client Documents by Stage\_archive\` | Dated pre-change copies of the templates |
| `incorp-doc-generator (<label> <date>).skill` | Packaged builds of Engine B |
| `Generated\` | Output; `_samples\` holds reference packs. The pack is `00`-`06` plus the pre-printed registers and certificates; document `00 - Confirmation of Particulars` (dropped 17 Sep 2026) was restored on 29 Oct 2026 as the pre-incorporation confirmation step |

History — kept for reference, not used:

| Path | What it was |
|---|---|
| `engine\` | The standalone Python engine, superseded by the skill's `scripts/` |
| `engine_backup_pre-improve 2026-07-19\` | Its pre-hardening state |
| `Templates\` | Templates as at May 2026 — legacy per-document pack, `pack-sp\` holds the retired SP originals |
| `Templates 1\` | A June 2026 snapshot of the whole project |
| `Skills Backup 2026-08-14\` | Skill bundles as at 14 Aug |
| `Incorp_Document_Generator_v2.0.0.html` | The original May 2026 single-file generator |
| `_to_delete\` | Staged for deletion |

Not part of the generator: the root-level `CIF - *.docx` and
`Client Information Form - *.docx` files are standalone client-information forms, filled by hand.

---

## 10. Known divergences and open questions

Live issues, in rough order of how likely they are to bite.

1. **The 25% boundary differs between the engines.** `generate.py` gates RORC notices on
   shareholding strictly `> 25%` (`CONTROLLER_THRESHOLD_PCT`). The house rule, and the form's
   `deriveControllers()`, use `≥ 25%`. A holder at exactly 25% gets a notice from the form and
   none from the skill. **The form is right.** Fix is one comparison operator in
   `registrable_controllers()`.

2. **The unsuffixed `incorp-doc-generator.skill` is not the newest build.** It dates from
   19 Aug 17:09; `incorp-doc-generator (sp-restyle 2026-08-20).skill` is newer. Anyone installing
   the obvious filename gets a stale skill. Worth renaming or replacing.

3. **`SKILL.md` carries a stale legacy tail.** Everything below *"The sections below describe the
   older per-document-template flow"* documents the pre-master-pack world: `--template-dir`,
   `--skip`, the legacy 21-column paste order, ROND/RONS as sections G and H (they're now the
   Director's and Member's Resolutions), and a claim that the SP generator "stamps each with the
   pack ref footer" — `stamp_footer()` exists in `generate_sp.py` but is never called, and ref
   numbers were removed by the house rules. The `generate.py` module docstring also lists 01–06
   while the code writes 01–08.

4. **Dead code in the intake form.** `SP_ENG_LEFTOVERS` and `SP_FORM_LEFTOVERS` — the old
   hardcoded-leftover scrubbing constants (`SAMPLE BUSINESS NAME`, `SAMPLE BUSINESS NAME`,
   `OWNER NAME`) — are still declared but never referenced, since the SP templates were rebuilt
   clean. Harmless, and misleading to read.

5. **Documents 09–12 are intake-form-only.** Share certificates and the three registers are built
   by `buildRORC()` / `buildROND()` / `buildRONS()` in the browser. The Python `generate.py` stops
   at 08; only the legacy `generate_all.py` + `registers.py` path produces them.

6. **The packaged skill is a version behind the form.** As of 25 August 2026 only the intake form
   and the master pack carry the officers, share-class, per-holder-capital, constitution and
   confirmation-form work. `incorp-doc-generator.skill` still splits shares into fixed ordinary and
   preference columns, has no `«Constitution_Resolution»` or `«Officer_Appointment_Statement»`, and
   produces no document 00. **Re-cut it before anyone generates a pack through Claude rather than
   through the form** — see §7. (Resolved separately: the nominee director does now get their own
   Form 45, added 21 August.)

7. **Control-based registrable controllers aren't detected.** Only shareholding is tested. Anyone
   registrable by significant control — a right to appoint directors, for instance — must be added
   by hand.

8. **Multi-code SSIC renders on one line.** The value carries a newline rather than a Word line
   break. Data intact, layout wrong.

9. **Saved intakes are single-browser, single-machine.** Clearing browsing data wipes them;
   moving or renaming the HTML changes the `file://` origin and can orphan the history.
   Export/import is a small addition if that becomes a problem.

10. **"Read-only" documents are a Windows artefact, not a system fault.** Verified 20 Aug 2026:
    the generated `.docx` carry no `documentProtection`, no `writeProtection`, no Mark-as-Final,
    and no read-only bit in the zip. The causes are opening a document from *inside* the zip, or
    Protected View on a downloaded file.
