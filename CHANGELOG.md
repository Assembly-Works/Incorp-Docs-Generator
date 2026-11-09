# Incorp Docs Generator — Changelog

What changed, when, and why. Newest first.

Reconstructed from the dated backup files, archived templates, audit and change-summary notes,
and the project's own memory. Dates are taken from the files themselves. Where a backup is
labelled with one date but was written on another, the date the work actually happened is used.

---

## 9 November 2026 — RORC / ROND / RONS in the firm's Register Template shape

Joey: "help me to update the generator" (after the 8 Nov audit flagged the nominator particulars and the
19-column template). `tools/tests/audit/patch_registers_2026_11_09.py`.

- The three sheets of `07A - Company Registers` are now **RORC / ROND / RONS**, laid out exactly as
  `Register Template.xlsx` (the 19 columns AW keys and files, same wording and order, header in row 1), plus
  `Email Address` and `Contact Number` (prescribed since 16 Jun 2025). ROND and RONS then carry the
  **nominator's** particulars (reg 10: I/C, name, address, ID, nationality, DOB, aliases, UEN, legal form,
  jurisdiction, statute, register, email, contact); RONS ends with the shares held as nominee and the class.
  Dates in these sheets are DD/MM/YYYY as the template's headers ask. `Notice Sent` = the s386AG notice
  date (RORC) or the 13 / 14 notice date (ROND / RONS); `Confirmation Received`, `Changes` are for keying.
- One column map (`RC`, `NB`/`NC`, `NS_SHARES`/`NS_CLASS`) and row builders (`personCells`, `nominatorCells`,
  `personOf`, `nominatorOf`, `regRowsOf`) serve Part 1's book, the Part 2 attach path, the RORC/ROND/RONS
  proposals after a case, `dataFromBook` and the 13 / 14 notices.
- **Older company workbooks migrate on load** (`migrateRegisterSheets`): CONTROLLERS / NOMINEE DIRECTORS /
  NOMINEE SHAREHOLDERS rows are read into the new shape, the header row is rewritten on the next generate,
  the tab names are kept (the loader accepts either). `tools/rom_to_book.py` still writes the old shape —
  it is migrated the same way.
- Intake: nominee director's DOB / email / contact; authorised person (= ROND nominator) individual/corporate,
  DOB, email, contact (filled from the director pick); nominee shareholder's nominator individual/corporate,
  ID, nationality, DOB, email, contact — the holder's own particulars come from the matching section-4 row.
  Part 2 case forms ask the same of a nominator. 00 and notices 13 / 14 print them.
- Verified headless: plain + nominee packs; set-up → transfer (two-workbook flow); an old-shape company
  workbook + transfer to a nominee holder with a corporate nominator → migrated sheets with the new rows.

---

## 8 November 2026 — audit of the whole pack after the register changes

Joey: "audit again the amended docs and all the docs". Both a plain and a nominee pack (Part 1 + Part 2)
were generated headless and every document read against the corpsec-review incorporation checklist.
Fixed in `Incorporation Docs Generator.html` (embedded templates A, D, E re-patched together with the
stage-folder files and the master pack by `tools/tests/audit/patch_wording_2026_11_08.py`):

- **05 item 8 misstated the classes** — "10,000 ORDINARY share(s)" on a 7,000 ORDINARY + 3,000 PREFERENCE
  company. New `«Subscriber_Shares»` marker: one class → "10,000 ORDINARY shares"; several → "10,000 shares
  (7,000 ORDINARY and 3,000 PREFERENCE)".
- 05 item 4 grammar ("be situated at …, be confirmed") → "THAT the registered office of the Company at …,
  with effect from the date of incorporation, be and is hereby confirmed."
- 01 Engagement Letter and 04 NDA now describe the Company as "to be incorporated" — they are signed before
  incorporation and ratified by 05 item 9.
- 07A COMPANY sheet: Constitution printed its raw key ("model") → the label; the Directors line now includes
  AW's nominee director (`allDirectors(d)`), matching 05 item 2.
- Nominee shareholder share counts formatted like every other count (00, 07A, 14).
- Part 1 banner: a nominee shareholder who is not one of the section-4 shareholders, or shown with more
  shares than that holder has, is flagged (not blocking) — the 14 notice says "a member of the Company".

Still open by decision (unchanged): NDA issuing entity vs CSP registration (s145A); NDA cl 10.2 / 11.3;
Form 45 / 45B residential address for AW's nominee and secretary = AW office; secretary email/contact "—"
in 00 section C; ROND/RONS nominator particulars (reg 10 wants ID, DOB, email, contact — the sheets and
13/14 carry name, address, nationality) and the firm's 19-column register template shape; a nominee-only
board cannot be generated ("Add at least one director") — consistent with NDA cl 11.3.

---

## 7 November 2026 (latest) — company registers in Excel only; notices still printed

Joey: the RORC / ROND / RONS / directors' shareholdings notices are still needed, but the registers
themselves live only in Excel.

- Part 2 no longer prints `08 - Register of Registrable Controllers`, `09 - Register of Nominee
  Directors`, `10 - Register of Nominee Shareholders` or `12 - Register of Directors' Shareholdings` as
  Word documents. The registers are the sheets of `07A - Company Registers (COMPANY).xlsx`.
- The "Statutory registers" tick-list on the Part 2 work tab is now a one-line count per register
  (plus the controller-drift prompt); `REGISTERS` and the `build*` printers stay defined for the sheet
  layout. Notices 06, 11, 13 and 14 are unchanged.
- Verified headless: set-up run → 07, 07A, 05, 11, certificates; transfer → 07, 07A, s165 notices,
  new certificates.

---

## 7 November 2026 (later) — two register workbooks; no ROM / RODS prints; 00A folded into 00

Joey: the Register of Members and the Register of Directors / Secretaries are ACRA's and downloaded from
BizFile, so 15 / 16 are gone. The company registers (RORC, ROND, RONS, directors' shareholdings) go into
one Excel; the share register stays separate. 00 and 00A were doubling up, so 00A is withdrawn.

- Part 2 now writes **`07 - Register of Share Certificates (COMPANY).xlsx`** (REGISTER + STATUS) and
  **`07A - Company Registers (COMPANY).xlsx`** (COMPANY, CONTROLLERS, NOMINEE DIRECTORS, NOMINEE
  SHAREHOLDERS, DIRECTORS SHAREHOLDINGS, HISTORY). `freshBook("share"|"company")`; aux sheets carry their
  own `zip` so `writeSheetRows` edits the right workbook (`S.zip2`, `S.bookName`). Loading takes one or
  both files in any order (`onFiles`, `attachCompanyBook`, `PENDING_AUX`; the file input is `multiple`);
  a case run with only the share register says the company registers were not rewritten. An older
  combined book (`S.legacyCombined`) is split into the two files the first time it is generated — its
  REGISTER sheet is rebuilt that once (team formatting on that sheet is not preserved on the migration).
- 15 / 16 no longer produced (`buildROM` / `buildRODS` stay defined, unused).
- 00A withdrawn; 00 now shows issued AND paid-up capital and each controller's email / contact number;
  the Part 1 status line after generation carries the three BizFile reminders (paid-up input, secretary in
  Position Holders, central RORC / ROND at incorporation). `buildKeyingSheet` stays defined, unused.
- Verified headless: set-up run → 07 (2 sheets) + 07A (6 sheets); reload company file then share file →
  transfer → both written back, 07A gains the s164 rows; legacy combined book → split on generate.

---

## 7 November 2026 — fixes from Joey's end-to-end trial (JADEROCK, Downloads\TRIAL)

Audit of a full Part 1 + Part 2 run. Fixed in `Incorporation Docs Generator.html`:
- 05 item 5 printed an underline for a secondary SSIC the company does not have → "None — no secondary
  activity registered".
- Form 45 items (ba) nominee-by-way-of-business and (bb) EP holder / MOM consent are now struck where
  inapplicable: (ba) stays only for the nominee director, (bb) only for a FIN holder (`strikeForm45`).
- 15 Register of Members had an empty "Amount paid" → taken from the intake per holder and class.
- Money formatting: 11's consideration ("SGD 1 paid up" → "SGD 1.00"), 00A's issued / paid-up and
  per-holder amount; 00A prints "—" for a missing company email / phone instead of " / ".
- 07 COMPANY sheet "Incorporation pack reference" was blank and HISTORY read "certificates 001–001" on a
  one-member company: the sidebar hand-over now carries the pack reference (`__ref`) and a single
  certificate reads "certificate 001".
- 06 RORC notice pre-fills "Date on which you became a controller" with "On the incorporation of the
  Company" for a subscriber-controller (was a blank line nobody filled).
- Part 1 now notes (not blocks) a share count under 10: one share cannot be partly transferred later
  without a s71 subdivision — raise 100 shares for the same capital with the client before lodging.
Left as is: Form 45B residential address blank for AW's secretary (contact address given — AW's choice);
the Engagement Letter still carries no fee figure (quote + invoice, per Joey, 6 Nov).

---

## 6 November 2026 (night) — several Client Information Forms, added one after another

Joey: only one CIF could be attached. The picker always allowed multi-select, but each selection replaced
the previous one, so adding the company form first and the individual forms afterwards lost the first.
Each selection is now ADDED to the forms already read (`addCifFiles()`; a file of the same name replaces
its earlier read); the review line lists every form with a × to drop it, "add another form…" and "start
over"; forms can also be dragged onto the card. Verified headless: company .docx, then an individual .pdf,
then two more .docx in three separate selections → one review of four forms; removing one re-plans.

---

## 6 November 2026 (evening) — Client Information Forms as PDF

Joey: the generator could not read a CIF returned as a PDF. The Part 1 CIF card now takes `.pdf` as well as
`.docx`. pdf.js 3.11.174 (legacy build + worker, Apache-2.0) is embedded so the file stays offline-capable
(it is now ~2.3 MB). A PDF saved from Word or filled in Acrobat is read from its text layer: positioned items
are grouped into lines and split into cells at column boundaries learned from where cells start across the
whole document (so justified text is not split), then read with the CIF label dictionary
(`tools/cif_labels_en.json` → `window.CIF_LABELS_EN`, plus the ZH map): a known label opens a row, text in
the value column is the value (over line and page breaks), label-column text under a label is its hint and
is dropped, ALL-CAPS headings close the row, running headers/footers are skipped, ☐ / ☒ survive as glyphs,
and the shareholding table is read by header column positions (wrapped header lines, numbered rows, a
squeezed "shares %" cell split). Reader: `tools/tests/cif/pdf_cif.js` (`window.CIF_PDF`, usable in Node
too); the browser glue (`window.readCifPdf`, OCR) lives in `cif_module.js`. The result has the Word
reader's shape, so the review table, the fill and the CRM record are unchanged. A page with no text layer
is rendered and sent to Tesseract.js (eng + chi_sim), fetched from jsDelivr the first time — internet
needed — and the review notes that tick-box answers cannot come from a scan. Chinese dates with spaces
("1990 年 8 月 15 日", as PDF extraction renders them) parse. An earlier reader of the same design
(`pdf_module.js`, commit 0f8a9b3) is superseded by this one.

Verified headless: the four EN forms and the two ZH forms as LibreOffice-exported PDFs
(`tools/tests/cif/pdf/`, `e2e_pdf_cif.js`) read to the same intake as the Word originals; the OCR path
could not be exercised from the test container (CDN blocked) — the first real scan on Joey's machine is the
test; it fails with a plain message when the engine cannot load. Word end-to-end suites still green.

---

## 6 November 2026 (later) — Engagement Letter: no "Schedule A"; Register of Members and of Directors & Secretaries printed

Joey: remove the Schedule A wording. Clause 3 of template A (stage-2 file, master pack section A, and the
embedded copy) now reads "The agreed fees for this engagement are as set out in our quotation accepted by
the Client and in the invoice issued for the engagement." instead of pointing to a schedule that never
existed. On the open audit item about the registers the invoice promises, the Part 2 set-up run now also
prints `15 - Register of Members` (one line per holder per class, from the live certificate rows —
`membersFromRows()`) and `16 - Register of Directors and Secretaries` (directors incl. the nominee, a
non-director CEO, the secretary, appointed on the incorporation date); a later case run re-prints the
Register of Members. Both carry a footer saying the operative registers for a private company are ACRA's
electronic ones (s196A / s173) and these are the company's working copies. Not touched, still for decision:
the NDA issuing entity vs the CSP registration (s145A) and NDA cl 10.2 / 11.3.

---

## 6 November 2026 — audit fixes: no double allotment, 45B limbs struck, s171(1E) guard, s164 register, RORC columns, ROND/RONS notices, keying sheet

Joey asked for an audit of the whole incorporation process against the firm's review checklist and approved the
mechanical fixes. In `Incorporation Docs Generator.html` (and the stage-3 / master-pack template E):

- **Subscriber shares are no longer allotted twice.** At incorporation 05 is the First Directors' Resolution
  alone (`AW_RESOLUTIONS` builds `firstdir` only); G and H stay for a genuine later allotment. The FDRIW gains
  three items — subscriber shares as a s63(3) deemed allotment with the certificates to issue within 60 days,
  ratification of the pre-incorporation Engagement Letter / NDA / s386AG notices (dated from the pack's own
  date, carried as `pack_date` on the sidebar record), and the s165 / s164 note — numbered after item 7 or 6
  depending on whether the officer item is present (`«Item_Shares»` etc.). Same insertion made in
  `AW Master Incorp Template Pack.docx` section E and the stage-3 `E - First Directors' Resolution.docx`.
- **Form 45B item 2** (the s171(1AA) limbs, public companies / s171(1AB)) is struck through on merge
  (`strikeSecretaryLimbs`) — the prescribed form's own "delete where inapplicable".
- **s171(1E) guard**: the Part 1 banner warns and `generatePack()` refuses when the only director (nominee
  included) is also the secretary.
- **Register of Directors' Shareholdings (s164)**: new book sheet `DIRECTORS SHAREHOLDINGS` (`BOOK.rds`),
  seeded at set-up from directors / CEO × holdings, written up by a later case alongside the s165 change
  notice, printed as `12 - Register of Directors' Shareholdings`.
- **RORC register** gains `Email address` and `Contact number` (appended columns 11–12, so `r[9]` stays
  "Date ceased"), in the book, the 08 print and the controller rows a case adds.
- **13 - Nominee Director's Notice (s386AL)** and **14 - Nominee Shareholder's Notice (s386ALB)** — built in
  the house style (`nomineeNotices`), dated the incorporation date, in the set-up run.
- **00A - BizFile Keying Sheet** with the Part 1 pack (`buildKeyingSheet`): every screen field as it is to be
  keyed — issued AND paid-up, the secretary in Position Holders, controllers with email / contact and the
  central RORC / ROND / RONS lodgement at incorporation, CSP declaration prerequisites. Internal, not signed.
- s165 notices at incorporation also cover a non-director CEO who holds shares.
- Process strip: "KYC evidence & screening approved" (ticked by name) before the CRM record.
- Still for decision (not changed): Engagement Letter "Schedule A" fee schedule; Register of Members / of
  Directors & Secretaries (ACRA's electronic registers for a private company) vs the invoice wording; the NDA
  issuing entity vs the CSP registration (s145A); NDA cl 10.2 deposit and cl 11.3 Operating Director.

Verified headless: sample pack = 7 files (00, 00A, 01–03, 06, particulars); Part 2 set-up = 05 (FDRIW with items
8–10), 07 (8 sheets), 08 (12 columns), 11, 12, certificates; ZH nominee company adds 09 and 13; the s171(1E)
guard blocks a Jonathan-director + Jonathan-secretary pack; transfer between two directors still produces the
two s165 change notices and writes the s164 sheet up.

---

## 5 November 2026 — Director's Shareholding Notice (section 165)

Joey's `DirectorShareholdingNotice.template.docx` joins the stage-3 templates as two files:
`I - Director's Shareholding Notice (s165) - on becoming a director.docx` (the s165(1)(a) notice, derived
from Joey's template with the "change" wording adjusted) and `I2 - … - change in interest.docx` (Joey's
template as sent, s165(1)(b)). Both are embedded as `window.DSN_TEMPLATES`. The template uses `{Field}`
markers and `{#holdings}…{/holdings}` / `{#transactions}…{/transactions}` table-row loops, so Part 2 has a
small `mergeCurly()` for it (paragraph-joined text, row cloning; header too).

- **Set-up run** (after incorporation): `11 - Notice of Director's Interest in Shares (s165) (COMPANY).docx`
  — one notice per director who takes shares at incorporation, dated the incorporation date, holdings
  Nil → acquired, "Subscriber shares taken on the incorporation of the Company", consideration from the
  paid-up amount; nominee shareholders get "Registered holder, as nominee for …". Combined into one file.
- **Case run** (transfer / allotment / buy-back): one `Notice of Director's Interest in Shares (s165) -
  NAME (COMPANY).docx` per director whose active holdings changed between the book as loaded and the
  book as applied — before / acquired or disposed of / after per class, change date = the case date,
  notice date = today, transactions from the case labels. The COMPANY sheet of the register book now
  carries a `Directors` line (name (ID); …) so a later case can tell a director from any other holder;
  an older book without it produces no notice and says so.
- Not built: the s164 register of directors' shareholdings itself (the 3-day entry the notice triggers).

---

## 4 November 2026 (later) — the resolutions move to after incorporation

Joey: the Directors' and Members' Resolutions are passed by the company, so they can only be made
once ACRA has incorporated it. The sequence is now KYC (CIFs, Artemis, CRM record approved) →
document 00 Confirmation of Particulars signed by the client + the consents (01 Engagement Letter,
02 Form 45, 03 Form 45B, 04 Nominee Director Agreement) + 06 RORC Notices (kept in this stage at
Joey's choice, signed in the same session) → lodge with ACRA → then, in one Part 2 run, 05 Resolutions
together with the register book 07, registers 08–10 and the first share certificates.

- Part 1's pack is now 00–04 and 06. The 27 Oct 2026 pre-print of 08–10 and the certificates is
  withdrawn (`AW_PREPRINT` is still defined, no longer called).
- The merge values that both halves need are computed once in `mergeBase(d, genDate)`, factored out
  of `generatePack()`; `window.AW_RESOLUTIONS(data)` builds 05 from the same collected intake with
  the real UEN and incorporation date («Company_UEN», «Company_Reg_Date» in the First Directors'
  Resolution; the Director's and Member's Resolutions keep their by-hand date line). Part 2's set-up
  run (`S.fresh`) adds it to the client-folder files beside 07–10 and the certificates.
- Process strip: "Confirmation & consents out" → "Particulars confirmed (signed)" (ticked by hand,
  before lodging) → … → "Resolutions, registers & certificates issued".
- Tab and header wording follow the new order. Verified headless: sample pack = 6 files without 05;
  Part 2 set-up writes 05 carrying UEN 202612345K and "1 December 2026", 07, 08 and the certificates;
  the CIF → CRM → pack → Part 2 run from earlier today still passes.

---

## 4 November 2026 — signed CIFs go into the generator; the CRM record is drafted and approved there

Joey: not everyone on the team uses Claude, so the signed Client Information Forms must be able to go
straight into the generator, the AW CRM record must be drafted and **approved by a person before anything
is loaded**, and the ID number and date of birth are to be stated plainly rather than held back. Four
additions to `Incorporation Docs Generator.html`, all on the Part 1 tab:

- **Start from the signed Client Information Form** (new card above section 1). Drop the completed CIFs —
  the company form plus one Individual / Corporate form per director and shareholder, English or Chinese,
  Word format. They are read in the browser (JSZip + DOMParser; nothing is uploaded), with the same rules
  as `tools/cif_to_crm.py`: two-, three- and four-cell rows, tick boxes held in a nested one-row table,
  a ☐ No / ☐ Yes table that follows its question as a paragraph, `<w:br/>` line breaks. Every value is
  listed with the box it will fill before anything is filled; individual forms are matched to the
  directors and shareholders on the company form by name or ID, and a form that matches nobody asks
  where it goes. "Fill the intake with these" fills the empty form (paid-up per holding split pro rata
  from the company totals), tints what it filled green (`.from-cif`, until edited — re-applied on reopen),
  and remembers which forms were read (`rec.cif`). KYC declarations (PEP, sanctions, source of wealth…)
  are not printed anywhere; they are carried into the CRM record as notes.
- **10 · AW CRM record** (new card after section 9). "Build the CRM record from this intake" builds the
  whole record from `collect()` — organisation, registered address and contact channels, one person per
  director / shareholder / officer / secretary / nominee (given and family names, nationality ISO2,
  residency, ID type **and number**, **date of birth**, expiry, PEP flag, email, phone, residential
  address), corporate shareholders, every relationship with its attributes (director_of, officer_of,
  shareholder_of with shares / class / pct / nominee, controller_of ≥25%, secretary_of), notes and a
  "to confirm" list (name split guessed, NRIC holder citizen-or-PR, missing ID or DOB). Someone approves
  it by name; any later change to the intake marks the approval stale and it must be rebuilt and approved
  again (hash of the record). "Mark as loaded into the AW CRM" records who loaded it and the CRM reference.
  The record is written as `CRM Record (COMPANY).json` with the pack (status draft / approved in the file
  and in the manifest note), by "Save the CRM record file…", and again by the Part 2 set-up run with the
  UEN, date and `lifecycleStatus: live` filled in for the write-back. The generator never writes to the
  AW CRM itself — the approved file is what gets loaded.
- **Process strip** under the tabs for the open company: CIF read → intake checked → CRM record approved →
  pack generated → loaded into AW CRM → incorporated → registers & certificates issued → CRM updated with
  UEN (the last is ticked by hand). The sidebar row shows a "CRM approved / CRM ✓" chip.
- `AW_REGISTER.current()` / `AW_REGISTER.meta(fields)` for the extra keys on a company record (`cif`,
  `crm`); both travel in the shared company list.

`tools/cif_to_crm.py` reads the 1 Nov 2026 Individual and Corporate forms again (depth-counted rows,
cells and tables; `First Name` / `Last Name`; Chinese dates; corporate customer form) and its
`console_only` block now simply states the ID number and date of birth. Verified headless (Playwright,
`tools/tests/cif/`): four EN forms and two ZH forms read → intake filled → record approved → edit marks it
stale → re-approved → pack of 10 files incl. the CRM record → reload keeps the tints → Part 2 set-up with
UEN → register book, RORC register, three certificates and the re-issued CRM record. Prior file:
`Incorporation Docs Generator (backup pre-cif-crm 2026-11-04).html`.

---

## 31 October 2026 (later) — the company list can be shared with colleagues

Joey: the sidebar only showed the companies incorporated on his own machine. The list stays in each
browser's `localStorage`, but it can now be joined to **one shared JSON file** on OneDrive / SharePoint:
"Share the list with colleagues…" in the sidebar footer picks (or creates) `AW Incorporations (shared).json`
— same format as a backup, so an existing backup can be the shared file. The file handle is kept in
IndexedDB, so each browser picks it once; after a restart Chrome may ask to "reconnect" (one click). The
browser merges with the file on load, 1.5 s after every save, every minute, and whenever the window
regains focus; the newer record wins by id, both ways. A company removed from the list becomes a
**tombstone** (`deleted:true`) so the removal reaches colleagues instead of the company reappearing;
re-adopting its particulars file brings it back. "Clear all" disconnects this browser from the shared
file first, so it never empties the shared list. Pack references now start above the highest `AW-YYYY-nnnn`
anyone in the list has issued, so two machines do not both issue 0001. Chrome / Edge only (File System
Access API); other browsers keep the browser-only list. Prior file: `Incorporation Docs Generator
(backup pre-shared-list 2026-10-31).html`.

---

## 31 October 2026 — scenario audit; two Part 2 defects fixed

Thirteen Part 1 scenarios and a full Part 2 cycle (hand-over, set-up, a 25%-crossing transfer, an
allotment to a nominee) were run headlessly against the live file and every document read back.
Two defects fixed. **Sidebar hand-over lost the registrable controllers:** the sidebar stored
`collect()`, whose `controllers` was the hidden manual section (always empty), while the >=25%
derivation ran only inside `generatePack()`. "Use this intake" therefore built a register book with
an empty CONTROLLERS sheet, offered no document 08 at set-up, and the first later case re-added every
existing controller with the case date. `collect()` now derives the controllers itself
(`window.deriveControllers`, exported from the engine), so the snapshot, the particulars JSON and the
pack all carry the same list. **`#genCount` destroyed on generate:** Part 2's `generate()` set
`genBtn.textContent`, deleting the span inside the button, so every later `render()` threw and the
count, register note and button state froze for the session; it now saves and restores `innerHTML`.
Still open, by decision: no hard stop on a pack with no local director and no nominee; a nominee
shareholder who is the >=25% holder gets the RORC notice instead of the nominator; no look-through
prompt for a 100% corporate shareholder; "(not a director)" label on an officer copied from a
director; allottee-table numbers unformatted. Prior file: `Incorporation Docs Generator (backup
pre-audit-fixes 2026-10-31).html`.

---

## 29 October 2026 (night) — manual particulars beside the CRM pre-fill

Joey's rule: the CRM fills most of the intake, but there must always be room to key things in by hand.
Two additions to Part 1. **Provenance:** a record built by `tools/crm_to_intake.py` now carries
`source.crm_fields` / `crm_rows`; on opening it the generator tints those inputs blue with the title
"From AW CRM — edit if needed", and the tint clears the moment the field is edited (35 fields marked on
the OHMSWEETOHM test; editing `co_email` cleared its mark). **Section 9 · Additional particulars:**
repeating heading / particulars lines with a *print* tick, saved and restored with the intake
(`ROWS.extra`), carried in `collect().extras`, printed in document 00 as a new section F (the documents
list and declaration become G and H when it is present), and written to the particulars JSON. An
**internal notes** box is saved with the intake but stripped from the particulars file, which goes to
the client folder. Headless run: 11 documents; a printed line appears in 00, an unticked one does not;
extras and notes survive reload → reopen. Prior file: `Incorporation Docs Generator (backup pre-extras
2026-10-29).html`.

---

## 29 October 2026 (evening) — templates live in their stage folders

On Joey's instruction the originals moved out of `Templates 2` into `Client Documents by Stage\`: the master pack at the
top; A, B, C, D, F under *2 - Confirmation and signing pack*; E, G, H and the certificate reference under
*3 - Post-incorporation*; SP-A / SP-B under *Sole proprietorship*; the CIFs (EN / ZH, their bilingual
masters and the internal full set) under *1 - Onboarding and KYC*, the Existing Company CIF under its own
folder. `Templates 2` is gone; its test harnesses are in `tools/tests/`, its Archive in `_archive/`
(git-ignored). Every tool re-pointed (`apply_house_style`, `update_consent_forms`, `update_engagement_cdd`,
`split_cif_languages`, `update_cif_fields`); `build_stage_folders.py` retired. The generator is unchanged —
it embeds the sections, it does not read the folder at run time.

---

## 29 October 2026 (later) — house style, single-language CIFs, CRM pre-fill

**Times New Roman, justified, everywhere.** `tools/apply_house_style.py` rewrote both master
packs, sections A–H, SP-A / SP-B and every CIF: all `w:rFonts` to Times New Roman (eastAsia
kept for Chinese), theme fonts dropped, styles / headers / footers included; body paragraphs
outside tables justified, centred and right-aligned lines untouched. The generator's `para()` /
`cell()` builders (documents 00, 08–10, the RORC rows) now emit the font too, and
`tools/update_consent_forms.py` writes it so a Form 45 rebuild cannot bring Arial back. Rendered
through LibreOffice every pack document reports a single serif face; page counts unchanged.

**CIFs are no longer bilingual.** `tools/split_cif_languages.py` turns each bilingual master
into an `(EN)` and a `(ZH)` form: Chinese-only paragraphs drop out of EN, English-only out of ZH,
mixed lines (checkbox options, headings, the title) are kept with the other language's words
removed — acronyms and the firm's name survive in ZH, `SECTION A` becomes `第A部分`, list
numbers carry across. Layout: `Templates 2\Client Information Form\` holds the client-facing
EN / ZH files, `Full (Artemis, internal)\` the full set, `_bilingual masters\` the authoring
copies (moved there from the root and the client folder). `tools/cif_to_crm.py` reads the ZH
forms through `tools/cif_labels_zh.json` (115 labels) and maps 否 / 是 / 护照 / 中国 etc.

**AW CRM → generator.** `tools/crm_to_intake.py` converts one company's CRM records into a
Restore file; the generator's Restore → open fills the whole intake. Verified headless on
OHMSWEETOHM: Restore reports *1 added*, `collect()` returns the company, FYE, secretary (from
the directory), shareholder and nominee director, and the pack generates 11 documents with no
markers — only the CRM-masked NRIC / passport / DOB fields print as blanks. Found on the way:
the generator refuses to generate when the only director is the nominee ("Add at least one
director"), which is how OHMSWEETOHM is recorded in the CRM.

---

## 29 October 2026 — Form 45 and 45B brought up to ACRA's current prescribed text; CDD clause

ACRA amended **Form 45** with effect from 6 May 2026 (s154(1)(a)(iii) commenced the same day):
a new non-disqualification limb for convictions under ss 50–55A of the Corruption, Drug
Trafficking and Other Serious Crimes (Confiscation of Benefits) Act 1992, and a new paragraph
(bc) in which the director acknowledges their statutory obligations and undertakes to use the
company only for legitimate purposes. The pack's Form 45 turned out to be several revisions
older than that — no LLP / VCC Act limbs, no SFA items, no (ba) registered-CSP nominee item, no
(bb) EP item, no interpreter option — so section B was rebuilt from the prescribed text rather
than patched. **Form 45B** was likewise brought to the 9 June 2025 version, which adds the
s155B no-debarment statement, and now carries the † note on paragraph 2.

The text was taken from ACRA's own PDFs (the Form 45 PDF is a scan; it was OCR'd in the browser
and proof-read against the announcement). The merge fields are unchanged (`Director_*`,
`Secretary_*`, `Company_Name`, `Company_UEN`), so the generator's merge code needed no change.

Also added: a **customer due diligence clause** in both engagement letters (two bullets under
"Responsibilities of the Client" in section A; a new section 5 in SP-A, Acceptance renumbered
to 6), reflecting the firm's obligations as a registered corporate service provider under the
Corporate Service Providers Act 2024.

**Mechanics.** Two idempotent scripts, `tools/update_consent_forms.py` and
`tools/update_engagement_cdd.py`, rewrite the paragraph spans in `Templates 2\AW Master Incorp
Template Pack.docx`, `Templates\AW Master Incorp Template Pack.docx`, the A / B / C / SP-A
section files, and re-embed those sections into `Incorporation Docs Generator.html`. Section
breaks, headers and footers are untouched. Rendered through LibreOffice: Form 45 is four pages,
Form 45B one page, the engagement letters keep their previous page counts. Headless Chromium
loads the generator with no console errors and decodes the new sections with the expected
markers. `Templates/pack/` (legacy engine) was deliberately left alone. Prior file:
`Incorporation Docs Generator (backup pre-form45 2026-10-29).html`.

**Later the same day — CIFs feed the CRM; Form 45B address line.** The Client Information Forms
gained the rows the CRM and the pack need (name split, pass type, nominee + nominator, EP / MOM
consent, company contacts, constitution, directors table, MD / CEO, nominee's authorised person,
per-holder capital, the three non-shareholding controller limbs) via `tools/update_cif_fields.py`,
and `tools/cif_to_crm.py` turns a completed form into the CRM payload (person / organisation /
addresses / contacts / relationships, with identity numbers and DOB fenced off as console-only).
Verified on programmatically filled copies of the Individual and New Incorporation forms.
Form 45B now prints the secretary's directory address on the *Contact Address* line (it is the
firm's office, not a residence) and leaves Residential Address blank. End-to-end run of the
generator with the sample intake: 8 documents, no markers, two 4-page Form 45s merged per
director, CDD clause present in document 01.

**Document 00 restored.** `00 - Confirmation of Particulars` is produced again (dropped 17 Sep
2026) as the pre-incorporation confirmation step: the client checks and signs the company
particulars, every director / officer / secretary / shareholder block and the detected
controllers before anything is lodged. Section E now also asks, with tick boxes, the three
non-shareholding controller limbs (≥25% voting rights; appoint / remove a majority of directors;
significant influence or control) and whether anyone listed is a nominee — the questions the
tool cannot derive. Per-holding paid-up amounts print with thousands separators (`SGD 7,000.00`,
the mismatch noted on 17 Sep). Headless run: 9 documents, no markers. Prior file:
`Incorporation Docs Generator (backup pre-confirm00 2026-10-29).html`.

README gains a "Statutory forms: the versions in use" section and a "Client Information Forms →
AW CRM" section; the stale "nominee gets no Form
45" limitation (the generator has issued one since the nominee work) is replaced by the real
limitation — items (ba) / (bb) are not struck automatically.

---

## 27 October 2026 — registers and first certificates print with the signing pack

Joey's practice is to prepare the whole pack in one sitting and lodge with ACRA afterwards, so
Part 1's "Generate documents" now also prints the Register of Registrable Controllers, the
Register of Nominee Directors / Nominee Shareholders (where the intake has one) and the first
share certificates, beside documents 01–06. The UEN and the incorporation / "date became" dates
print as underline blanks to complete by hand once ACRA's confirmation is in; the status line
lists `Company_UEN` and `Date_of_Incorporation` among the blanks.

**How it works:** Part 2 exports `window.AW_PREPRINT(data, ref)`, which runs the same register
builders, the same book layout and the same certificate template as the set-up run, on a copy of
the intake with the UEN and dates blanked. The register book (07, xlsx) is *not* written here —
it is still built on the "After incorporation" tab once the UEN is known, and that run writes the
same file names (08–10 and `Share Certificates No …`), so the finished copies replace the blank
ones. The company's row stays at *pack out* until then. Part 2 is otherwise unchanged.

Verified headless (Playwright): a two-shareholder intake downloads 01–06 + 08 + certificates +
particulars; the register header reads `UEN: ______________`, no «markers» survive, the
particulars JSON still carries an empty UEN; the Part 2 set-up with a keyed UEN and date still
builds the seven-sheet book. Prior file: `Incorporation Docs Generator (backup pre-preprint
2026-10-27).html`.

## 22 October 2026 — the RORC notice is pre-filled again, and checked against ACRA's prescribed form

Joey asked for the pack to be re-checked against current ACRA requirements and for the Notice of
Registrable Controller to be populated by the generator. Since 17 Sep the notice had printed
tables 1(a)/1(b) as blank lines because Joey's new `F - RORC Notice.docx` carried no `«RC_*»` /
`«RCE_*»` markers — the data was being computed and thrown away.

**Template F (Joey's layout kept, four changes):** every value cell in tables 1(a) and 1(b) now
carries its marker, so the controller's own table is pre-filled and the other table prints as
blank lines, as before 17 Sep · an **Aliases (if any)** row added to 1(a) — item 1(a)(ii) of
ACRA's prescribed form, which the template lacked (`«RC_Aliases»`, no intake field, so it prints
as a blank line for the addressee) · **item 2** of the prescribed form added (does the addressee
know of any other registrable controller — Yes/No, particulars on a separate sheet) · the reply
line now reads *to «Company_Name» at «Registered_Office_Address», or by email to
corpsec@assemblyworks.co* — the prescribed form sends the reply to the company's address, and it
used to print the company's name with nowhere to send it. The 1(b) jurisdiction cell prints
*Singapore — Companies Act 1967* for a Singapore holder (the row asks for the statute too). Prior
template in `Templates 2\Archive\F - RORC Notice (pre-fill 2026-10-22).docx`.

**Form 45 (B):** clause (iv) no longer refers to "5 years preceding 12th November 1993" — a
fossil from the 1993 statutory form — but to the 5 years preceding the statement; a new clause
(vii) covers s155A (3 or more companies struck off within 5 years) and s155B debarment, which
ACRA's current disqualification list includes and the form did not; the closing clause is now
(viii). **Form 45B (C):** `Legal Profession Act (Cap. 161)` → `Legal Profession Act 1966`,
`Accountants Act (Cap. 2)` → `Accountants Act 2004` (2020 Rev Ed short titles). Prior templates in
`Templates 2\Archive\`. All three re-embedded in `window.TEMPLATES`; backup of the tool at
`Incorporation Docs Generator (backup pre-rorc-fill 2026-10-22).html`.

**Checked and left alone:** s173C(a)/(b) consent references, s161 allotment authority, s171(1AA)
secretary qualifications, s386AB/AC/AG citations, "Companies Act 1967" naming, the 25%-or-more
controller test, the no-controller amber warning. **Still out of sync, flagged not fixed:**
section F inside `AW Master Incorp Template Pack.docx` is still the old notice; the packaged
skill is still behind.

**Verified** (Playwright + Chromium against the live file): individual 70% + corporate 30% →
two notices, 1(a) filled for the individual and 1(b) for the company, no `«marker»` survives in
any document · five holders at 20% → five documents and the amber warning · Form 45 prints (iv),
(vii), (viii) as intended · Form 45B prints the new short titles. Samples in `Generated\_samples`.

---

## 17 September 2026 (later still) — document 00 dropped, templates folder reconciled

**`00 - Confirmation of Particulars` is no longer produced**, on Joey's instruction. The pack is
now `01`-`06` plus `Company Particulars (COMPANY).json`. `buildConfirmation()` is left in the
file, unused: restoring the document is three lines, and the pack's numbering never depended on
it — 00 sat above the signing pack precisely so it could be added or removed without renumbering
anything. `AW Master Incorp Template Pack.docx` has no 00 section and never did (it starts at
SECTION A), so nothing was removed from the pack itself. `ARCHITECTURE.md` updated.

**Templates 2 reconciled with the tool.** All ten templates the generator embeds were hashed
against the folder and are **byte-identical**: A-H, SP-A, SP-B. Nothing needed rewriting. Note
that `Share Certificate Template Data.docx` is no longer an embedded template at all — Part 2
builds certificates programmatically — so it sits there as reference only.

A stale `Incorporation Intake Form.html` (4 Sep, the superseded pre-merge tool) was sitting in
Templates 2 where someone could open it instead of the live file. Moved to
`Templates 2\Archive\Incorporation Intake Form (superseded, do not use 2026-09-17).html`. The
live tool stays in the project root and is not copied here — two live copies is how the intake
form and the share tool drifted apart in the first place.

**Still out of sync, flagged not fixed:** section F inside `AW Master Incorp Template Pack.docx`
is the old RORC notice; the standalone `F - RORC Notice.docx` is Joey's new one.

**Verified** (Playwright + Chromium, four scenarios, all green): the pack is 01-06 with no 00 ·
numbering otherwise untouched · commas in the share fields still give 7000/3000 and two RORC
notices · five holders at 20% still give the amber no-controller warning · a blank share count
still stops generation · no `«marker»` survives in any document.

---

## 17 September 2026 (later) — a comma emptied the whole pack

Joey ran the generator on a real company and got no RORC notice, and resolutions that allotted
**0 shares**. One cause, not two.

`collect()` read the share count as `Number(val(r,'s_shares'))`. `Number("7,000")` is `NaN`, so
every shareholder arrived at the document builders holding **0 shares**. From there: the allottee
tables printed 0, the total fell back to the sum of zeros, `deriveControllers` divided by a total
of 0, nobody reached 25%, and document 06 was skipped — correctly, on data that was wrong three
steps earlier.

**What made it invisible.** The form already had `numOf()`, which strips commas, and section 5's
banner and the section 6 preview both used it, so the screen read "✓ Shares and paid-up capital
agree with the totals in section 1" and listed both controllers at 70% and 30% while `collect()`
was returning zeros. Two parsers for one field, disagreeing. `parseInt("7,000")` is 7, which is
why the preview's percentages still looked right.

**Fixed:** one parser. `numOf` and a new `numStr` are exported on `window` and used by
`collect()` (shareholder shares, the section 1 total, nominee-shareholder shares),
`deriveControllers`, and the RORC preview outside the closure. **Any future numeric field that a
person types must go through `numOf` — never `Number()` or `parseInt()` on a raw input value.**

**New hard stop:** a named shareholder whose share count will not parse, or is zero, now blocks
generation and names the shareholder. A resolution allotting nothing is not a document worth
producing. The stop message was reworded — it claimed section 5 exceeded section 1, which is now
only one of the reasons it can fire.

**Joey's RORC notice template adopted.** `Templates 2\F - RORC Notice.docx` replaced with the
file he supplied and re-embedded in `window.TEMPLATES`; the old one is in
`Templates 2\Archive\F - RORC Notice (superseded 2026-09-17).docx`. Its four markers
(`Controller_Name`, `Company_Name`, `Notice_Date`, `Secretary_Name`) all resolve from `base`.
**Two consequences, both flagged to Joey:** it carries no `«RC_*»` / `«RCE_*»` markers, so tables
1(a) and 1(b) print blank for the addressee to complete — the 26 Aug pre-fill is gone; and its
reply line reads "Please send your reply to «Company_Name»", which prints the company's name
rather than corpsec@assemblyworks.co. Section F of `AW Master Incorp Template Pack.docx` now
differs from the standalone F.

**Verified** (Playwright + Chromium, four scenarios, all green): commas in the share fields now
produce 7000/3000 and two RORC notices · plain numbers unchanged · five holders at 20% still
produce six documents and yesterday's amber warning · a blank share count stops generation and
names the shareholder · no `«marker»` survives in any document in any scenario.

**Found, not changed:** the same holding prints as `7,000` in document 00 and `7000` in document
05's allottee table, and paid-up amounts print raw (`SGD 7000.00`) in both. Awaiting Joey.

---

## 17 September 2026 — the RORC notice stops going missing quietly

Document **06 - RORC Notices** is produced from the registrable controllers the form derives from
the shareholdings, one notice per controller. When nobody reaches 25% there is no controller to
write to, so the document was skipped — correctly — but the only trace was a `console.warn`. The
status line read "Generated 6 documents" and nothing said which one was absent or why.

That is the case that matters most. Control does not only come from shares: a voting or
shareholders' agreement, significant influence over the board, or whoever sits above a corporate
shareholder all make someone a registrable controller, and none of them are visible to the
arithmetic. Section 386AG turns on reasonable grounds to believe, not on the shareholding. A
silently missing document 06 is the one place this tool could let a 2-business-day lodgement
deadline pass unnoticed.

**What changed:**

- `generatePack` carries a `rorcNone` flag, raised where the notice is skipped, and the status
  line now says in amber that document 06 is missing on purpose, why, what else to check, and
  that a company with no controller must still keep a register saying so.
- Section 6's preview banner turns **amber** instead of green when no shareholder reaches 25%,
  and says no notice will be generated rather than only "add shareholders in section 5".
- The footnote `buildRORC` prints on the Register of Registrable Controllers said "**more than**
  25% of the shares or voting rights" while `deriveControllers` uses **25% or more** — the house
  rule confirmed 19 July 2026. The register now matches the rule the tool applies. Note that
  `engine/generate.py` still gates on `> 25%`, so the packaged skill and the form still disagree
  at exactly 25%.

Exact-string replacements that fail loudly, as usual. Backup:
`Incorporation Docs Generator (backup pre-rorc-warning 2026-09-17).html`.

**Verified** (Playwright + Chromium, against the live file): two individuals 70/30 still produce
two notices with table 1(a) pre-filled and 1(b) blank · a corporate holder at 100% produces one
with 1(b) filled and 1(a) blank · "date on which you became a controller" fills from the
incorporation date · five holders at 20% produce six documents **and** the new amber warning ·
the preview banner is amber with no controller and green with one · the register footnote prints
"25% or more". The three producing scenarios came out byte-identical to before the change.

---

## 4 September 2026 — the nominee registers stop being typed

Until today only two of the four registers were event-driven. The certificate register was
(transfer, allotment, buy-back), and the RORC was half — the tool re-tested the 25%
shareholding limb on every case and offered the change. The **Register of Nominee Directors**
and **Register of Nominee Shareholders** were not on the engine at all: they were written once
at set-up from the Part 1 intake and no case ever touched them again. A nominee arrangement
created by a later transfer, or a nominee director appointed the following year, reached its
register only if somebody remembered to open the workbook — and those two registers carry a
7-day update and a **2-business-day** lodgement into ACRA's central register.

**The nominee question, asked on the event.** Nothing in a share register says whether a holder
holds for himself; no arithmetic will ever work it out. It is known at one moment only — when the
arrangement is made — so the `holder` field type now carries an optional nominee block: a tick
box, and behind it the nominator's name, address and nationality/jurisdiction. Ticked, the case
proposes the Register of Nominee Shareholders row, with the shares and class taken from the
certificate the same case issues, so nothing is keyed twice. Declared per case as
`nominee:{field,reg}`; set on the transferee and the allottee.

**Two new cases, which move no certificate at all.** `Director appointed` and `Director ceased`.
They exist because the Register of Nominee Directors otherwise has no trigger. `plan()` returns
empty `edits`/`adds` — the contract working as designed — and the preview says so instead of
drawing an empty table. A nominee appointment is refused without the nominator's name, since the
register cannot be written without it.

**Ending an arrangement is derived, not asked.** A nominee shareholder left with no live shares
after the case has stopped being one; a director who has ceased has stopped being one. Both are
offered as tick boxes, never assumed. Rows are **closed off with a date ceased, never deleted**,
the same rule the RORC already followed.

**Also:**

- `holder` fields take `parts:[…]` — the cessation case asks for a name and nothing else, the
  appointment for name and ID, and `readCase` tolerates the missing inputs.
- `buildROND` / `buildRONS` printed only the **first** nominee. They now print every row in the
  book (`nominee_directors` / `nominee_shareholders` from `dataFromBook`), the singular keys kept
  for the intake's own shape.
- The HISTORY line names only the registers the case actually touched — a director change no
  longer claims to have updated the Register of Share Certificates.
- Undo already snapshotted `nd` and `ns`, so nominee changes roll back with everything else.
- Applied movements no longer read "certificate(s) none" for a case that issues none.

Built as `patch4a/b/c.py` against `Incorporation Docs Generator.html`, exact-string replacements
that fail loudly. Backup: `Incorporation Docs Generator (backup pre-nominee 2026-09-04).html`.

**Verified** (Playwright + Chromium, 30 checks, all green): nominator fields stay hidden until
asked · a nominee transfer proposes the RONS row and writes it with the right shares and
nominator · undo rolls it back · a director appointment writes ROND and is refused without a
nominator · a cessation closes the row off and the row stays · a nominee who transfers everything
away is closed off unprompted · both nominee rows print in the register document with the date
ceased on the closed one · a plain transfer still proposes the RORC and draws its certificate
table · seven sheets and the certificate register survive the round trip.

**Still outstanding:** `window.CASE_TEMPLATES` remains empty, so the new cases list their
resolutions as "still to come" exactly as the share cases do. The three non-derivable RORC limbs
(voting power, right to appoint a majority of directors, significant influence) are still never
asked. README.md and ARCHITECTURE.md still describe the pre-merge single-file intake form and
have not covered Part 2 since 2 September.

---

## 26 August 2026 — the RORC notice fills itself in

**A corporate shareholder *is* a registrable controller.** Checked against s386AB and ACRA's
guidance (v2) before building anything, because the answer decides what the notice says. The
corporate entity itself goes in the register as a **corporate controller** — not its director,
authorised person or the individual who signs the reply. The individuals behind it are recorded
*as well* only when the chain is not broken: under para 7.1.2 of ACRA's guidance an upstream
controller is **not registrable** if its interest runs solely through a body that keeps (or is
exempted from keeping) its own register — a Singapore company or registered foreign company, a
listed corporation, an LLP, an express trustee, a VCC. A **foreign** corporate shareholder not
registered here breaks none of that, so both it and its beneficial owners are registrable. This
corrects the suggestion made on 25 August, which said the controller was the beneficial owners
rather than the company — it is the company, and sometimes both.

**The notice now arrives pre-filled.** Section F's two particulars tables carry markers:
`«RC_*»` for 1(a) individual (full name, residential address, email, contact, nationality, ID
number, date of birth, date became controller) and `«RCE_*»` for 1(b) legal entity (name, UEN,
registered office, email, contact, legal form, jurisdiction, corporate register name, registration
number on that register, date became controller). Each notice fills the table for **its own**
controller type and leaves the other as underline blanks — which is exactly right, since the
notice tells the addressee to complete whichever sub-paragraph applies to them. The addressee now
checks and corrects rather than writing everything out.

`RC_` / `RCE_` markers are **excluded from the "blank lines to complete by hand" report**. They are
the addressee's to fill, not ours, and listing the eighteen fields of the inapplicable table on
every run buried the blanks that do need our attention.

**Replies come to us.** `Please send your reply to «Company_Name»` became
`Please send your reply to corpsec@assemblyworks.co`.

**Two new shareholder fields, shown only for a corporate holder** (`holderType()` toggles them):
**legal form** and **corporate register in that jurisdiction**, the latter filling itself with
"Accounting and Corporate Regulatory Authority (ACRA)" when the jurisdiction is Singapore. Both
feed 1(b) and the confirmation form. The date field was relabelled *Date of birth / incorporation*.

**Item 7 names the offices it is actually filling.** The heading became
`7.  «Officer_Appointment_Heading»`, built from the distinct positions — so an alternate director
no longer appears under a heading reading "Managing Director / Chief Executive Officer". The strip
in `dropOfficerAppointments()` now anchors on that marker rather than on fixed heading words.

**An officer can consent to act as a director.** A tick on each officer row — *Also consents to act
as a director — produce a Form 45* — adds them to the Form 45 list. Ticked per officer rather than
inferred from the position: an alternate director consents under s173C(a), a Managing Director or
CEO who is not a director does not.

**Constitution wording simplified** at Joey's request — item 1 now reads "THAT the Model
Constitution, as registered with ACRA, be and is hereby adopted…" or "THAT the Company's own
customised constitution, as registered with ACRA, be and is hereby adopted…". The Twentieth
Schedule citation is gone; the resolution only has to record which one was adopted.

**Duplicate holdings are flagged.** The same holder listed twice in the same class now raises a
note — each row issues its own share certificate, so two rows for one holding would issue two
certificates. A note, not a block: a genuine second tranche of the same class does happen.

**Verified, not changed — one certificate per class already works.** A holder with two classes gets
two rows, so the Register of Share Certificates seeds two certificates (001 ORDINARY, 003
PREFERENCE for the same person) while keeping them on **one portfolio number**, which is the point
of the portfolio column. `Share Register & Certificates.html` already carries `Class` into every
certificate it prints and tracks holdings `byClass`, so the chain is consistent end to end. Its
allotment form still takes the class as free text where the intake form now offers a dropdown —
worth aligning, not done here.

**Verified, not changed — where directors and officers land.** Traced by generating a pack with two
directors (one also MD), a non-director CEO, an alternate director and the nominee service on, then
searching every document:

| | 00 | 01 | 02 | 03 | 04 | 05 | 06 | 08 | 09 |
|---|---|---|---|---|---|---|---|---|---|
| director (also MD) | ● | ● | ● | | ● | ● | ● | ● | ● |
| second director | ● | | ● | | | ● | ● | ● | |
| CEO, not a director | ● | | | | | ● | | | |
| alternate director (Form 45 ticked) | ● | | ● | | | ● | | | |
| nominee director | ● | | ● | | ● | ● | | | ● |
| secretary | ● | | | ● | | ● | ● | | |

Non-director officers reaching only the confirmation form and item 7 is correct — they do not
consent as directors, are not members, and are not controllers.

**Verified.** Five scenarios plus the SP flow: 46 documents, all XML well-formed, no dangling
relationships, no surviving `«markers»`, item 7 present or absent as expected, saved-intake
round-trip clean.

---

## 25 August 2026 — officers, share classes, per-holder capital, and a confirmation form

Seven changes Joey asked for in one pass. Master pack, intake form and the eight standalone
sections all moved together; the Python skill has **not** been re-cut yet and is a version behind
(see *Parity* at the end).

**Company secretary can be keyed in.** The dropdown now offers **Other — key in manually** beside
the two firm appointees, revealing name, ID type and number, nationality, address, email and
contact. Those four particulars go straight into Form 45B's `«Secretary_*»` markers. Previously a
secretary outside `SECRETARY_DIR` got their name swapped in but kept Loo Yun Haw's NRIC and
address — the H4 finding from the June 2026 audit. `secretaryDetails()` resolves the secretary
once, keyed-in values winning over the directory, never the other way round. **H4 is closed.**

**Nominee director gets the same treatment** — a picker (`nd_pick`) offering the two appointees or
*Other*, which fills name, ID, address and the new nationality box. Those stay editable. The
nominee's own Form 45 now takes its nationality from that box rather than only from the directory.

**Managing Director and Chief Executive Officer.** Two ticks on each director row (*Also Managing
Director* / *Also CEO*) for the common case, plus a new **section 4 · Other officers** for an MD,
CEO or alternate director who is *not* a director, with a copy-from-a-director picker. Both feed
**item 7 of the First Directors' Resolution**, a new numbered item:

> 7.  Managing Director / Chief Executive Officer
> THAT «Officer_Appointment_Statement».

Most companies have neither office, so when nobody holds one `dropOfficerAppointments()` deletes
the heading and its resolution outright — an unfilled marker would print as an underline blank,
which reads as an appointment nobody made. Item 7 is deliberately **last**, so removing it
renumbers nothing. The marker is also excluded from the "blank lines to complete by hand" report
when the block is being stripped.

**Model vs customised constitution.** A required picker in section 1. Item 1 of the First
Directors' Resolution became `THAT «Constitution_Resolution», retrospective from …`, filled with
either the Model Constitution wording (Twentieth Schedule, Companies (Model Constitutions)
Regulations 2015) or the customised-constitution wording. It also prints in the company
particulars on the new confirmation form.

**Paid-up capital per shareholder, in any currency.** Each shareholder row carries its own
**paid-up amount** and **currency**, defaulting to the company currency. The company-level total
auto-sums from those rows and stops tracking the moment it is typed into — the same
manual-override trick as the financial year end, with a *Reset to sum* link. Per-holder amounts
are the truth; the old pro-rata split of a company total is now only the fallback for when nobody
keys an amount in.

Mixed currencies are handled in the allottee table: with one currency the column header carries it
(`Consideration (SGD)`) and the cells hold bare amounts; with several the header reads
`Consideration (as stated)` and each cell carries its own (`USD 8,000.00`). `capitalCurrencyLabel()`
decides which.

**Class of shares.** The free-text class box became a dropdown — ORDINARY, PREFERENCE, REDEEMABLE
PREFERENCE, NON-VOTING ORDINARY — with **Other — key in** revealing a free-text box for anything
else. A company may have several classes: one shareholder row per **holding**, so a holder with two
classes gets two rows.

The allottee table in sections G and H was restructured to suit. It used to have fixed columns for
ordinary and preference shares, which could not express a third class:

| before | after |
|---|---|
| Name of Allottee · No. of Ordinary Shares · No. of Preference Share(s) · Consideration | Name of Allottee · **Class of Shares** · **No. of Shares to be Allotted** · Consideration |

`«Ordinary_Shares_Allotted»` and `«Preference_Shares_Allotted»` are gone, replaced by
`«Share_Class»` and `«Shares_Allotted»`. `ALLOTTEE_FIELDS` and `allotteeRows()` follow.
`expandAllottees()` now fills the anchor row even when there is only one shareholder (it used to
return early below two rows and leave the single row to the ordinary value merge).

**New document — `00 - Confirmation of Particulars`.** Everything that would be keyed into BizFile,
laid out for the client to check and sign before anything is lodged: company particulars
(including the constitution and the class list), a block per director with their offices, a block
per non-director officer, the nominee director and their authorised person, the secretary, a block
per shareholding, the registrable controllers, a list of the supporting documents we need, and a
declaration with a signature block. Authored from scratch with the `para()` / `kvTable()` helpers
rather than from the master pack — it is a working form, not part of the signing pack. Numbered
**00** so it sits above the pack and the pack's own numbering is untouched.

**New fields collected**, all for the confirmation form and all optional: date of birth, email
address and contact number for every director, officer and shareholder; holder type
(individual / corporate) and nationality / place of incorporation for shareholders; company email
and contact number. Registrable controllers inherit date of birth, email and contact from the
shareholder row they are derived from, and their Individual / Corporate type now comes from the
holder-type box rather than from the kind of ID number keyed in — a corporate shareholder used to
appear in the RORC register as an individual.

**Section renumbering in the form.** 4 · Other officers is new, so shareholders moved to 5,
registrable controllers to 6, nominee director to 7 and nominee shareholder to 8. The
local-director banner and the RORC preview text were updated to match. The RORC preview also now
says percentages are measured against every share issued whatever the class, and to check voting
rights where a non-voting class is involved — the ≥25% test does not distinguish classes.

**Saved intakes.** The history map gained the new fields, the new `off` row kind, checkbox reading
(`readCell`) and `normaliseRow()`, which collapses the class dropdown plus its free-text box back
into one `class` value and the officer position the same way. Round-trip verified: fill, reopen in
the same browser, Load — rows and fields identical, custom class names survive.

**Shareholders cannot exceed the company totals.** Section 1 states how many shares the company
has and how much capital is paid up; section 5 hands those out. A banner above the shareholder rows
now compares the two on every keystroke, and **over-allotment stops generation outright** —
`allotmentCheck()` runs in `generatePack()` before anything is merged, and the alert names the
numbers ("the shareholders below hold 12,000 shares, but section 1 says the company has 10,000 —
2,000 too many"). Why a hard stop rather than a warning: the resolutions would allot shares the
company never had, and the paid-up figure would contradict section 1 — ACRA would reject it.

Under-allotment is only a note, in an amber banner: it is the normal state halfway through keying,
and unallotted shares are a real if unusual position. Holdings in a currency other than section 1's
are listed as **not checked**, so they cannot pass silently — there is no company-level total in
that currency to measure them against.

While wiring this up, a bug in `syncCapital()` surfaced: it compared the box's value against
`dataset.sum` **before** any sum had been recorded, so the field's own starting value ("1.00") was
flagged as hand-keyed on the very first update and the auto-sum never took over on a fresh form.
It now only treats a change away from a sum it actually filled as manual.

**Verified.** Three scenarios generated headless — the sample two-director case, a plain
single-shareholder / customised-constitution / keyed-in-secretary case, and a mixed case with a
corporate shareholder in USD, a third share class, a non-director CEO and the nominee service on.
28 documents: all XML well-formed, no dangling relationships, no surviving `«markers»`. SP flow
re-checked against the current form file. Confirmation form and resolutions rendered through
LibreOffice for a visual check.

**Parity.** `incorp-doc-generator.skill` is now a version behind: it has none of the new fields,
still splits shares into ordinary and preference columns, and knows nothing about the constitution
picker or item 7. Re-cut it before anyone generates a pack through Claude rather than the form.

---

## 21 August 2026 — one file per stage instead of one per document

**Pack combined into six documents** *(`combine-pack`)*
A client folder used to hold a dozen files — a Form 45 per director, three separate resolutions, a
certificate per shareholder. The pack now delivers:

| | File | Contains |
|---|---|---|
| 01 | Engagement Letter | — |
| 02 | Form 45 – Consent to act as Director | every director's Form 45, one per page |
| 03 | Form 45B – Consent to act as Secretary | — |
| 04 | Nominee Director Agreement | only when the nominee service is on |
| 05 | Resolutions | First Directors' · Director's · Member's, in that order |
| 06 | Share Certificates | every certificate, one per page |
| 07 | RORC Notices | one notice per registrable controller |
| 08 | Register of Share Certificates (.xlsx) | — |
| 09 | Register of Registrable Controllers | — |
| 10–11 | Registers of Nominee Directors / Shareholders | only when applicable |

**How the combining works.** `combineDocx()` makes each document its own Word **section**, so its own
page size, margins, page border, header and footer travel with it — the Member's Resolution keeps its
"Member's Resolution | … | Page n of m" footer when it follows the First Directors' Resolution, and a
share certificate keeps its decorative border. The old `concatDocx()` (a plain page break, one
section for the lot) could not do that: it would have stamped the First Directors' Resolution's
footer on all four pages.

Mechanically: each appended document's `sectPr` is moved into an empty paragraph so it still governs
the pages before the break, and is forced to `nextPage` — the share certificate's own `sectPr` says
`continuous`, which would otherwise run the certificates together. Header, footer and image parts
are copied in with fresh relationship ids and content-type overrides, **deduplicated by content**, so
documents cut from the same template share one header part instead of piling up copies. Bookmark and
drawing ids are renumbered, keeping each bookmark's start and end paired. Only the first document's
styles, numbering and settings survive, which is safe because every group is one template lineage.

Verified: all seven combined documents are well-formed, have no dangling relationships and no
uncovered parts; page counts add up with no blank pages; each section shows its own footer; and both
certificates keep their border.

**Template parity checked the same day.** All eleven templates embedded in the intake form are
byte-identical to `Templates 2\` — A–H, the share certificate, and both SP templates.

---

## 21 August 2026 — register of share certificates

**Certificate register added to the pack, as an Excel workbook** *(`register-of-share-certificates`)*
The pack now generates **`10 - Register of Share Certificates (COMPANY).xlsx`** — a real .xlsx, not
a Word table, because that is how the register is maintained. The intake form gained a small
OOXML writer (`buildXlsx` / `xSheet` / `xCell`, on top of the JSZip it already carries; no external
library) so it can emit spreadsheets as well as documents: header row in the AW navy with white
bold text, frozen at row 1, autofilter across the headings, tuned column widths, certificate numbers
as text so `001` keeps its zeros, share counts as numbers formatted `#,##0`, and Date Issued as a
real date formatted `d mmmm yyyy`. Its columns are Joey's own register workbook
(`Share Cert Template Data.xlsx`, sheet REGISTER) reproduced exactly — fifteen columns in his
wording and order: **Certificate No., Class, No. of Shares, Company Name, Company UEN, Share Issued
to, Identification type, Identification Number, Address, Portfolio, Date Issued, Status, Details of
transfers (e.g. transferor name,date of transfer), New Certificate Number, Certificate Surrendered
Number**. The workbook's second sheet is his **STATUS** sheet — Active, Surrendered, Repurchased,
Unclaimed, Transferee Pending, with the definitions verbatim.

At incorporation the pack fills Certificate No. (001, 002, …), Class, No. of Shares, Company Name,
Company UEN, the holder's name, ID type, ID number and address, **Portfolio** (numbered per holder,
so the same person keeps one portfolio number across every certificate ever issued to them),
**Date Issued** (the incorporation date) and **Status = Active**. The three transfer columns stay
empty for the team to complete when a certificate is transferred or surrendered.

Earlier drafts were wrong and are recorded here so the reasoning is not repeated: columns of my own
invention (date cancelled, remarks) were removed; the certificate's authorisation block was added;
both were then superseded by the workbook, which is now the single source of truth for this
register's shape; and the Word version was replaced by the .xlsx. Identification
Type carries the same label the certificate prints (NRIC No., FIN No., Passport No., UEN,
Company No.), following each holder's keyed-in ID type. The certificate number is the running
number, so there is no separate "No." column, and the rows are in the same order and numbering as
the certificates the pack issues (09a, 09b, …), so register and certificates can never drift. A
totals line gives certificates issued and shares certificated.

**Certificates numbered from 001** *(`cert-001`)*
Certificate numbers are now three digits — 001, 002, … — which is the format the certificate
template's own field always specified (`MERGEFIELD Certificate_No \# "000"`) but never produced,
because the engine writes the field's cached result rather than letting Word evaluate it. One
`certNo()` helper feeds the certificate body, the filename (`09a - Share Certificate No 001 …`) and
the register column, so the three can never disagree.

The registers that follow it shifted up: RORC is now 11, Register of Nominee Directors 12,
Register of Nominee Shareholders 13.

A nominee shareholder entered in section 7 is not listed — the pack issues no certificate for it,
and it has its own register (13). Enter it as a shareholder in section 4 if a certificate is to be
issued in its name.

*A register of members was built first, by mistake, and reverted in the same session — the pack has
no register of members.*

---

## 21 August 2026 — financial year end becomes an input

**FYE field in the intake form** *(`fye-field`)*
Section 1 of the intake form now has a **First financial year end** date field. It auto-fills from
the AW rule — the last day of the month before the month of incorporation, in the following
calendar year (incorporated 21 August 2026 → 31 July 2027) — and follows the incorporation date
until someone types over it. Once keyed by hand it is left alone, and the line beside it says
whether the date on screen is the rule value or a non-standard one, quoting what the rule would
have given. "Reset to rule" puts it back on the rule.

Whatever is in the field is what reaches the documents: `«First_FYE_Date»` and
`«Financial_Year_End_DDMMM»` in the Financial Year End resolution of section E (First Directors'
Resolution) are filled from it, not from the incorporation date. This matters because ACRA assigns
the incorporation date after lodgement — before, the FYE clause could only ever come out as an
underline blank; now the expected year end can be keyed in and the resolution prints complete.

Saved intakes keep the field, including a hand-keyed non-standard date. The skill's
`generate_all.py` already honoured a supplied `company.fye_first` / `fye_ddmmm`, so both engines
behave the same.

**Item 6 loses its parenthetical** *(`fye-item6`)*
Resolution 6 of section E read "from the date of incorporation (`«Company_Reg_Date»`) to
`«First_FYE_Date»`", so with the incorporation date blank — its normal state at pack time — it
printed "from the date of incorporation (`______________`) to 31 July 2027". The
`(«Company_Reg_Date»)` was deleted from the master pack and from `E - First Directors'
Resolution.docx`, and the section re-embedded in the intake form. Item 6 now matches items 1–4,
which all say "from the date of incorporation" with no date, and the incorporation date still
appears once at the top of the resolution in the IT IS NOTED THAT line. Previous versions are in
`Templates 2\Archive\pre-fye-item6 2026-08-21`.

---

## 20 August 2026 — the house-rules day

Nine successive changes in a single working day, each saved as its own dated skill build. This is
the release that set the current look and behaviour of every document in the pack.

**Drafting notes stripped** *(09:57 — `notestrip`)*
The bracketed authoring notes — the FYE house rule, "repeat the signature block…", the Nominee
Director Agreement's include-when note — were deleted from the master pack so they can never
reach a client document. Form 45B keeps `[Delete categories that do not apply.]`, which is an
instruction to the signer rather than a note to the drafter.

**Dates and signatories** *(10:05 — `dates-signatories`)*
`Engagement_Date`, `Nominee_Agreement_Date` and `Notice_Date` now default to the date the pack is
generated. The incorporation date, UEN and everything derived from them stay blank — ACRA assigns
those after lodgement.

The nominee director now signs the **resolutions only**. Sections E and G get one signature block
per director plus a block for the nominee, deduplicated if the nominee is already a listed
director, and the nominee is named in the resolution body. Every other document is signed by a
substantive director — the Engagement Letter's acceptance block names the first **non-nominee**
director. The reasoning: the nominee is AW's own appointee, so having them accept the client's
engagement letter would be AW contracting with itself.

**Page furniture** *(10:26 — `header-footer`)*
The company block — name, `Company Registration No.`, `(Incorporated in the Republic of
Singapore)`, `(the "Company")` — moved into the Word **page header** for the resolutions
(sections E, G and H). G and H were given their own header parts (`header11`, `header12`) so the
RORC notice's header is unaffected. Section G lost its document title; H kept its.

**Three fixes** *(10:36 — `3fixes`)*
Roman-numeral list items got a 480-twip hanging indent — 360 was too narrow and `(vii)` was
colliding with its own text. Doubled periods were collapsed: company names end in `PTE. LTD.`, so
a template sentence period had been producing `PTE. LTD..`. And blank UENs began rendering as an
underline rather than an empty gap.

**Justify and underline blanks** *(11:47 — `justify-blanks`)*
Body text is justified throughout — including the from-scratch statutory registers, whose `para()`
helper now defaults to justify. Headings, the header block and centred form titles keep their own
alignment; table cells are left alone.

**Every unfilled field now renders as `______________`** — never an empty gap and never a visible
`«Marker»`. Both engines scan each section's body, headers and footers, blank whatever has no
value, and report the blanked names back so the user knows what to complete by hand. *This is the
rule Joey repeated most; treat it as non-negotiable.*

**Reference numbers removed everywhere.** Footers now read *Document name | Company | Page N of M*.
`«Pack_Ref»` is gone from the templates, the per-document footer stamp is gone, and the
`Pack Ref:` / `Ref: AW-…` lines were removed from the statutory registers and the SP pack too.
The pack reference now does one thing only: name the downloaded zip.

**One allottee row per shareholder** *(12:01 — `allottee-rows`)*
The share table in the Director's and Member's Resolutions repeats its data row once per
shareholder, each with their own holding and a pro-rata share of the paid-up capital. A single
shareholder, or unknown holdings, still gives one totals row. The Member's Resolution also gained
one signature block per member. Repetition happens at generation time by cloning the anchor row —
the templates keep a single block so they stay editable in Word.

**Sole proprietorship pack rebuilt** *(12:36–12:57 — `sp-address`, `sp-blanks`, `sp-restyle`)*
The two SP templates were re-authored from scratch by a new `scripts/build_sp.py`, which builds
them from the master pack's own Word package. Fonts, colours, heading styles, tables, header and
footer are now identical to the Pte Ltd documents: Arial 11, justified body, navy `Heading3`
sections, `ASSEMBLY WORKS` header, no reference number.

The old templates are retired. `Engagement Letter - SP - r2.docx` and
`SP Incorporation Form r1.docx` were riddled with hardcoded leftovers from the last manual edit —
*SAMPLE BUSINESS NAME*, *SAMPLE OWNER NAME*, *SAMPLE BUSINESS NAME*, *1 TEMPLATE STREET*, *OWNER NAME*,
*SAMPLE OWNER NAME* — patched over by scrubbing code. Both templates and all the scrubbing
machinery are gone. The originals remain in `Templates\pack-sp\` as history. The registered
business address now defaults to the AW registered office.

**Saved intakes** *(13:07)*
The intake form gained a **Saved intakes** card, so closing the page no longer means re-keying
everything. Up to 60 entries in `localStorage`, keyed by entity and business name, with a
debounced snapshot on every edit. Joey's choices: browser-only storage, auto-save as you type.
He declined export/import to a file, a shared copy in OneDrive, a manual Save button, and
save-on-generate.

**Also confirmed that day:** the "generated documents are read-only" complaint is a Windows
artefact, not a fault in the system. The generated `.docx` carry no document protection, no
write protection, no Mark-as-Final, and the zip entries are written so nothing extracts with a
read-only bit. The causes are opening a document from *inside* the zip, or Protected View on a
downloaded file. The form's status line now says "Extract it before opening".

---

## 19 August 2026 — the intake form becomes master-pack-driven

**The biggest correctness fix in the project's history.**

Until this point the intake form's *Generate documents* button used nine **legacy per-document
templates** baked into the HTML, last refreshed on 4 August, complete with hardcoded leftovers
like `247GAP PTE. LTD.`. The master pack had been rebuilt after that, so the form was quietly
producing documents that no longer matched the source of truth — **under 20% text similarity on
every document**. Joey's requirement was that the two must be identical.

The form now embeds the eight split sections of `AW Master Incorp Template Pack.docx` (A–H) as
base64, keyed by section filename, and fills the same `«Field»` markers with the same semantics
as the skill's `generate.py`. The two engines were verified document-for-document identical,
headers and footers included.

Decisions taken at the same time: the pack cover sheet (`00 - Pack Cover Sheet`) was dropped from
the zip; the `Pack Ref: AW-YYYY-####-X` footer stamp was removed from the merged documents; share
certificates and the registers were kept. The Nominee Director Agreement's include-when authoring
note was deleted from the template rather than stripped at generation time.

A repeatable sync procedure was written down at the same time, because this failure mode can
recur every time the master pack changes. It is in `ARCHITECTURE.md` §7.

---

## 14 August 2026 — Section F and a test plan

Section F of the master pack was updated. A scenario analysis and test plan was written covering
fourteen incorporation scenarios (S1–S14) — single and multi-director, foreign director with
nominee, corporate shareholder, alternate and unknown secretary, and the full range of
shareholding splits that gate the RORC notice, including the four-way 25% case. The hermetic test
harness `test_generator.py` builds synthetic templates in a temp folder and runs the real
generator across all of them, so it needs no access to the real template folder. Recorded result
at the time: 10/10.

The RORC document had by then been reconciled to the ACRA-style **"Notice to a New Registrable
Controller"**, authored with literal `«marker»` fields.

---

## 4–5 August 2026 — registers, zoom fix, underlines

Work on `generate_all.py` and `registers.py`: the statutory registers, authored from scratch
rather than merged from a template. A zoom-level fix and the first pass at underline placeholders
were saved as their own builds.

---

## 27 July 2026 — document edits

A round of wording and formatting edits to the pack templates, saved as its own build
(`pre-docedits`). The pre-edit copies of the eight templates are preserved in
`Templates\pack\_backup pre-edits 2026-07-19\`.

---

## 19 July 2026 — engine hardening

Three findings from the June audit were closed. The untouched original engine was preserved in
`engine_backup_pre-improve 2026-07-19\` for diffing and rollback. All changes were additive —
no legal template was edited.

**Numeric values no longer crash the merge.** `merge_engine.format_value()` had existed but was
never called, so a numeric value out of Excel — capital, share counts — raised
`Argument must be bytes or unicode, got 'int'` and emitted a partial pack. Three of eight
documents failed and the script exited 1, which was easy to miss. It is now wired into both the
simple-field and complex-field paths; ints, floats and dates coerce cleanly, dates rendering as
`30 April 2027`.

**Post-merge integrity scan.** A new `find_unresolved_placeholders()` scans each finished document
— body, headers and footers — for leftover chevron markers, the tell-tale of a field that was
inserted in Word but never populated. It reports rather than fails, so it never blocks a
legitimate run. It catches unfilled `«chevron»` fields, not gaps that render as blank underscores.

**Spreadsheet-driven runner.** `run_from_sheet.py` reads a record straight from the intake
spreadsheet, builds the JSON the generator expects, validates it, and dispatches to the right
generator — replacing the hand-built JSON intake that had drifted from the live schema. It
handles the sheets' real-world quirks: the Pte Ltd sheet has no capital columns so it defaults to
SGD 1,000 / 1,000 ordinary shares and says so; a company with no shareholder listed is assumed to
be owned by its first director; pass type is inferred from the ID pattern; the SP sheet's address
cell, which in one row held the SSIC description by mistake, falls back to the AW registered
address with a warning.

Validation was added: Pte Ltd requires a company name and at least one director, warns on a blank
SSIC, and warns when there is no Singapore-resident director and no nominee. Sole proprietorship
requires a company name, owner name and owner ID.

**Automatic RORC detection.** Registrable controllers are now derived on every run and never
entered by hand: any shareholder holding **25% or more** of the shares, boundary inclusive.
`derive_controllers()` computes them from the shareholder list and pulls nationality from the
matching director. The intake form's manual "Registrable controllers" section was replaced by a
live read-only preview. Verified against a mixed 30 / 25 / 20 / 25 holding: exactly three
controllers, the 20% holder correctly excluded and both 25% holders included.

Also this month: the sole-proprietorship flow was added to the intake form (12:55), and the
skill was flattened and re-packaged with the templates bundled in `assets/` so it runs
self-contained.

---

## 7 July 2026 — first sole-proprietorship pack

The first SP sample pack was generated — Engagement Letter and Sole Proprietorship Information
Form for `NATURAL GENIUS ACADEMY`, produced by `generate_sp.py` against the then-current
`pack-sp` templates.

---

## 19 June 2026 — the audit

A full audit of the bundled skill: static review of `SKILL.md`, `generate.py`, `merge_engine.py`
and the reference files, then twelve input scenarios run through the generator against the real
templates and the live intake spreadsheet, with rendered output inspected field by field.

The verdict: solid for the happy path it was built for, but **badly out of sync with the workflow
around it**. Three findings were severe enough to block trusting the output without manual
review.

- **C1 — the live spreadsheet schema no longer matched the generator.** The sheet had moved to the
  unified 43-column schema (`Pack_Ref`, `SSIC_Primary`, `Financial_Year_End_DDMMM`,
  `Registered_Office_Address`, …) while the generator and templates still consumed the legacy
  names, and `SKILL.md`'s paste order was the old 21-column one.
- **C2 — unmatched fields silently rendered the previous client's data.** The most dangerous
  behaviour in the system. When a MERGEFIELD was absent from the values, the merge engine left the
  template's **cached result text** untouched — no blank, no flag, no error. A test run produced a
  First Director's Resolution showing SSIC *47213 — RETAIL SALE OF CONFECTIONERY AND BAKERY* and
  *"the paid up capital of the Company be SGD 1.00"*, both leftovers from a previous sample. The
  document looked finished and plausible, and was wrong. **This finding is why the whole system
  now uses literal `«Field»` markers instead of MERGEFIELDs.**
- **C3 — numeric inputs crashed three of eight documents** and emitted a partial pack.

High-severity findings: the generator contradicted its own codified house rules on document
order and share-allotment language (H1); the `Pack_Ref` system was documented but entirely
unimplemented (H2); the carefully computed first FYE reached no document, because the template
used plain underscores rather than a merge field (H3); and an unknown secretary kept Loo Yun
Haw's NRIC on a consent form bearing someone else's name (H4). Medium findings covered unenforced
required fields, the unenforced local-director rule, unhandled multi-shareholder and corporate
shareholder cases, and no rollback on partial failure.

C3 and C2 were closed in July. C1 and H1 were closed by the August move to master-pack-driven
generation. **H4 remains open.**

---

## 16 June 2026 — the skill takes shape

The `incorp-doc-generator` skill was packaged with the master pack, the intake spreadsheet, the
consolidation plan, the three reference files, and the first `generate.py` and `merge_engine.py`.
A 129 KB bundle — the templates were not yet embedded. The whole project state at this point is
preserved in `Templates 1\`.

---

## 7 June 2026 — browser engine

`engine/web/browser_engine.js` — the first attempt at running the merge in the browser, the
ancestor of today's intake form.

---

## 20–29 May 2026 — the beginning

The GCCS and AW templates were consolidated into a single unified pack, `AW Master Incorp
Template Pack.docx`, with a written clause-by-clause plan explaining why each document was
chosen. The house rules were codified at the same time:

- **The FYE rule.** The first financial year end is the last day of the month immediately
  preceding the month of incorporation, in the calendar year following incorporation. Incorporate
  on 18 May 2026 and the first FYE is 30 April 2027, recurring every 30 April.
- **The Engagement Letter covers Corporate Secretarial and Registered Office services only.** It
  must not contain a nominee director clause — that is governed by a separate Nominee Director
  Agreement. The two are issued together when a nominee is required, but never merged.
- **All share-allotment language is excluded from the incorporation pack.** The subscriber's
  initial shares are registered with ACRA at incorporation by virtue of the Constitution; there
  is no need to allot them again in a resolution. Later allotments use the separate
  per-transaction templates.

`Incorp_Document_Generator_v2.0.0.html` — the original single-file generator — and the first
`Data - Pte Ltd Incorp.xlsx` intake spreadsheet date from 20 May. The first sample packs (`ACME
PTE. LTD.`, then `ARTEMIS VENTURES PTE. LTD.` on 29 May) were generated against them.

---

## Still open

Carried forward, not yet fixed. Detail in `ARCHITECTURE.md` §10.

| | Issue |
|---|---|
| 1 | The two engines disagree at exactly 25%: the form says registrable, the skill says not. The form is right. |
| 2 | `incorp-doc-generator.skill` (unsuffixed) is older than the newest dated build. |
| 3 | `SKILL.md` still carries a legacy tail describing the pre-master-pack flow. |
| 4 | Dead leftover-scrubbing constants remain in the intake form. |
| 5 | Documents 09–12 are produced by the intake form only. |
| 6 | The nominee director signs the resolutions but gets no Form 45 of their own. |
| 7 | Control-based registrable controllers are not detected — only shareholding is tested. |
| 8 | Multi-code SSIC renders on one line. |
| 9 | Saved intakes live in one browser on one machine. |
| 10 | Unknown secretary keeps the template's NRIC on Form 45B *(audit finding H4, June 2026)*. |
