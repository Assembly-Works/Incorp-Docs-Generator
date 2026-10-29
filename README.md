# Incorp Docs Generator

The Assembly Works system for producing the signing pack for a new Singapore business — a
Private Limited company (Pte Ltd) or a Sole Proprietorship (SP).

You fill in the client's details once. The system merges them into the firm's standard Word
templates and hands you a complete, correctly formatted set of documents ready to send for
signature.

*Last updated 20 August 2026.*

---

## The two ways to run it

Both produce the same documents from the same templates. Pick whichever suits you.

### 1. The intake form — the everyday tool

Open **`Incorporation Intake Form.html`** by double-clicking it. It opens in your browser and
runs entirely on your own machine — nothing is uploaded anywhere.

Fill in the form, then press one of the two buttons at the bottom:

| Button | What it does |
|---|---|
| **Generate to folder ▸** | Asks you to pick a folder and writes the documents straight into it. **Chrome or Edge only.** |
| **Generate documents (zip) ▸** | Downloads everything as a single `.zip`. Works in any browser. |

> **Always extract the zip before opening the documents.** Word opens files read-only when you
> open them from inside a zip. This is the single most common "why can't I edit this?" question.

### 2. Ask Claude

Say something like *"generate incorp docs for ACME PTE LTD"* and Claude runs the same engine
from the `incorp-doc-generator` skill. Useful when the details are already sitting in an email
or a spreadsheet row and you'd rather not re-key them.

---

## What you fill in

### Pte Ltd

| Section | What's needed |
|---|---|
| **1 · Company** | Name (required), registered office (required), primary SSIC code + description (required), optional secondary SSIC, paid-up capital and total shares. Leave **UEN** and **incorporation date** blank — ACRA assigns those after lodgement. |
| **2 · Company secretary** | Pick from the list. Loo Yun Haw, Jonathan and Yeo Shining have their NRIC, address and nationality on file and fill in automatically. |
| **3 · Directors** | One row each: name, ID type, ID number, nationality, address. Add as many as you need. |
| **4 · Shareholders** | One row each, plus number of shares. "Same as director" copies a director's details across. |
| **5 · Registrable controllers** | **Read-only.** Worked out for you — any shareholder holding **25% or more**. Don't type these in. |
| **6 · Nominee director** | Tick if AW is providing one. Defaults to Loo Yun Haw, Jonathan. |
| **7 · Nominee shareholder** | Tick if there is one, and give the nominator's details. |

### Sole Proprietorship

Switch the entity type at the top of the form. The Pte Ltd sections disappear and you get two
short ones instead: the **business** (name, SSIC, registered business address) and the **owner**
(name, ID, nationality, contact details). Sole proprietorships have no directors, secretary,
shares or resolutions, so none of that applies.

---

## What comes out

### Pte Ltd pack

| # | Document | When |
|---|---|---|
| 00 | Confirmation of Particulars | Always — the client checks and signs everything that will be keyed into BizFile *before* anything is lodged (restored 29 Oct 2026) |
| 01 | Engagement Letter | Always |
| 02 | Form 45 — Consent to act as Director | One per director (`02a`, `02b`, … when there's more than one) |
| 03 | Form 45B — Consent to act as Secretary | Always |
| 04 | Nominee Director Agreement | Only when a nominee director is engaged |
| 05 | First Directors' Resolution | Always |
| 06 | Director's Resolution | Always |
| 07 | Member's Resolution | Always |
| 08 | RORC Notices | One notice per registrable controller, combined into one file |
| 09 | Share Certificates | One per shareholder (`09a`, `09b`, …) |
| 10 | Register of Registrable Controllers | Always |
| 11 | Register of Nominee Directors | Only when a nominee director is engaged |
| 12 | Register of Nominee Shareholders | Only when a nominee shareholder exists |

Documents **09–12 come from the intake form only.** Ask Claude and you get 01–08; the share
certificates and the three registers still need the form. See `ARCHITECTURE.md`.

### Sole Proprietorship pack

| # | Document |
|---|---|
| 01 | Engagement Letter — Registered Office Address Services |
| 02 | Sole Proprietorship Information Form |

---

## How the documents are laid out

These are the firm's house rules. They're built into the system, so you shouldn't have to fix
them by hand — but it's worth knowing what to expect.

- **Anything you leave blank comes out as an underline** — `______________` — never an empty gap
  and never a stray `«Marker»`. The form lists every blank it inserted underneath the Generate
  button, so you know exactly what to complete by hand before sending.
- **No reference numbers on any page.** Footers read *Document name | Company | Page N of M*. A
  pack reference still names the downloaded zip, and nothing else.
- **Body text is justified.** Arial 11, navy headings, `ASSEMBLY WORKS` in the header.
- **Dates.** The engagement letter, nominee agreement and RORC notice are dated the day you
  generate. Incorporation date, UEN and financial year end stay blank until ACRA assigns them.
  The registers (08–10) and the first share certificates are printed with the pack too, UEN and
  dates as blank lines; the live register book and the finished copies come from the "After
  incorporation" tab once the UEN is through.
- **The nominee director signs the resolutions only** (05 and 06) and is named in the resolution
  body. Every other document is signed by a substantive director — the Engagement Letter's
  acceptance block names the first non-nominee director. The nominee is AW's own appointee, so
  having them accept the client's engagement letter would be AW contracting with itself.
- **One row per shareholder** in the share tables in documents 06 and 07, each with their own
  holding and a pro-rata share of the paid-up capital. The Member's Resolution also gets one
  signature block per member.

---

## Before you send: the checklist

1. **Extract the zip.** Don't open documents from inside it.
2. **Read the blanks list** the form printed under the Generate button. Every underline in the
   pack is listed there. Fill them or confirm they're meant to stay blank.
3. **Check the registrable controllers** in section 5 match what you expect. The rule is
   ≥ 25% shareholding. Someone registrable by *control* rather than shareholding — a right to
   appoint directors, say — is **not** detected automatically. Add that notice yourself.
4. **Check the local-director rule.** Singapore needs at least one NRIC or FIN director. A
   nominee satisfies it. Nothing in the system blocks you from generating without one.
5. **If the client has more than one SSIC code**, check it visually — two codes currently render
   on one line.
6. **Skim the first and last page** of anything unusual. The system is well tested, but it is
   producing documents a client will sign.

---

## Where the files live

Everything is in the project folder:
`OneDrive → Assembly → Claude → Incorp Docs Generator`

| Item | What it is |
|---|---|
| `Incorporation Intake Form.html` | **The form. This is the one you open.** |
| `Client Documents by Stage\` | The live templates, laid out by incorporation stage — the master pack at the top, the lettered sections, SP templates and CIFs in their stage folders (see its READ ME). |
| `Client Documents by Stage\AW Master Incorp Template Pack.docx` | **The single source of truth.** All wording changes start here. |
| `Generated\` | Sample output packs, for reference. |
| `incorp-doc-generator (…).skill` | Packaged builds of the Claude skill. The newest is the one with the latest date in its name. |
| `Templates\`, `Templates 1\`, `engine\` | Older snapshots. Kept as history; not used. |
| `README.md`, `ARCHITECTURE.md`, `CHANGELOG.md` | These documents. |

---

## Changing the wording of a document

**Edit `Client Documents by Stage\AW Master Incorp Template Pack.docx` — never the generated output, and never
the individual A–H files.** The master pack is the source of truth; everything else is cut from
it.

After editing it, the intake form has to be re-synced or it will keep producing the old wording.
That's a job for Claude — say *"the master pack changed, re-sync the intake form"* and the
procedure in `ARCHITECTURE.md` gets followed. Don't skip it: an out-of-sync form silently
produces last month's document.

---

## Statutory forms: the versions in use

Form 45 and Form 45B are **prescribed forms** (Companies Regulations, Second Schedule), so their
wording is ACRA's, not ours. The pack reproduces the current text with merge fields added:

| Form | Version reproduced | Where it lives |
|---|---|---|
| 45 — Consent to act as Director and Statement of Non-disqualification | **6 May 2026** (adds the CDSA 1992 money-laundering conviction limb and the (bc) legitimate-use undertaking; carries the LLP / VCC / SFA limbs and the (ba) CSP-nominee and (bb) EP items) | Section B of the master pack, `B - Form 45 …docx`, embedded in the generator |
| 45B — Consent to act as Secretary | **9 June 2025** (adds the s155B no-debarment statement) | Section C, `C - Form 45B …docx`, embedded in the generator |

ACRA amends these without much notice — the 6 May 2026 change coincided with s154(1)(a)(iii)
commencing. **Check [ACRA's forms page](https://www.acra.gov.sg/resources/guides-forms/registering-a-local-company-in-singapore-forms-templates/)
before each quarter's first incorporation.** When a form changes, update the text in
`tools/update_consent_forms.py` and run it: it rewrites both master packs, the B and C section
files and the embedded copies in the generator in one pass, and it is safe to re-run.

The engagement letters (sections A and SP-A) carry a customer due diligence clause reflecting
Assembly Works' obligations as a corporate service provider registered under the Corporate
Service Providers Act 2024 (in force 9 June 2025). `tools/update_engagement_cdd.py` is the script
that inserted it and is the place to amend it.

`Templates/pack/` still holds the **retired** per-document templates for the legacy Python
engine. Their Form 45 / 45B are the pre-2025 wording and are not maintained — do not generate
a client pack from them.

---

## Client Information Forms → AW CRM

The CIFs are **single-language**: each form exists as an English `(EN)` file and a Chinese `(ZH)`
file (Joey's rule, 29 Oct 2026 — no bilingual forms go to clients).

```
Client Documents by Stage\1 - Onboarding and KYC\
    CIF - Individual (EN).docx / (ZH).docx                       ← client-facing set
    CIF - Local Company (New Incorporation) (EN) / (ZH)
    CIF - Overseas Corporate Shareholder (EN) / (ZH)
    Full (Artemis, internal)\   the officer versions, with the internal sections
                                 (tax / FATCA, documents checklist, screening conclusion)
    _bilingual masters\         the authoring copies — edit these, then re-split
Client Documents by Stage\Existing company taking up our services\
    CIF - Local Company (Existing Company) (EN) / (ZH)
```

**Editing a form:** change the bilingual master, run `python3 tools/update_cif_fields.py` if it
is one of the standard field additions, then `python3 tools/split_cif_languages.py` (rewrites
every EN / ZH file and `tools/cif_labels_zh.json`) and `python3 tools/apply_house_style.py` on
the outputs. Never edit an EN / ZH file directly — the next split overwrites it.

The forms collect what the CRM and the incorporation pack need: given / family name; residency
pass type (EP / SP / WP / DP / LTVP); whether the person is a nominee and for whom; EP-holder MOM
consent (Form 45 item (bb)); company contact email / phone and contact person; constitution
choice; the proposed directors with ID, nationality and residency; MD / CEO; the authorised
person behind a nominee director; per-holder share class / amount paid; and the three
**non-shareholding** registrable-controller limbs.

**From a completed form to the CRM:**

```
python3 tools/cif_to_crm.py "<completed form>.docx" -o payload.json
```

reads a filled EN or ZH form (Word-ticked boxes `☒` and typed values; Chinese labels are mapped
through `tools/cif_labels_zh.json`) and writes the CRM payload: `crm.person` / `crm.organisation`
in the exact argument names of `crm_create_person` / `crm_create_organisation`, plus addresses,
contact channels and the director / shareholder / controller relationships with
`confidence: unverified` (flip to `confirmed` after Artemis screening). Identity numbers and
dates of birth land in `crm.console_only` — the CRM's tools never accept them, so a person keys
those in the CRM console. Screening inputs (PEP, sanctions, source of wealth, nominee, risk
rating) land in `kyc` and are carried as labels / notes until the CRM has fields for them.
Nothing is sent by the script: the JSON is reviewed, then Claude (or, later, the aw-register
API) makes the CRM calls. Hand-filled and scanned forms are read by Claude from the PDF instead.

---

## AW CRM → the generator (pre-filling the pack)

The generator cannot call the CRM, so the bridge is a **Restore file**:

```
python3 tools/crm_to_intake.py crm_export.json
```

takes the raw results of `crm_get_customer`, `crm_get_person_details` and `crm_list_addresses`
for one company (Claude gathers them — the docstring shows the input shape) and writes
`AW Incorporations - COMPANY (from CRM).json` in the generator's own backup format. In the
generator: **Restore** (left rail) → pick the file → open the company from the list. Name, UEN
and incorporation date if any, registered office, SSIC, FYE, constitution, contacts, secretary
(picked from the directory when it is one of ours), every director and shareholder with class /
shares / currency, and the nominee director with the authorised person are all filled. Identity
numbers and dates of birth come back **masked** from the CRM, so they stay blank and are listed
in the file under `source.to_key_by_hand` (and in the generator's own blanks list). Say "incorp
pack for X from the CRM" and Claude does the pull, the conversion and hands over the file.

Verified 29 Oct 2026 on OHMSWEETOHM's CRM record: 11 documents, no markers, the blanks being
exactly the masked fields.

---

## Client documents by stage

`Client Documents by Stage\` holds the templates themselves in sending order — 1 Onboarding and KYC, 2 Confirmation
and signing pack, 3 Post-incorporation, Sole proprietorship, Existing company — each with a READ ME saying who
signs what and what else to send. They are the originals (moved from `Templates 2` on 29 Oct 2026); the generator
and every tool read them from here.

---

## Keyed in by us: what the CRM does not hold

Pre-filled is never locked. After a CRM restore every field stays editable; the ones the CRM filled are
tinted blue ("From AW CRM — edit if needed") until someone types in them, so it is always clear what
came from the record and what was keyed by hand. Section **9 · Additional particulars** is the place for
anything the CRM has no field for — a condition agreed with the client, a special share right, an
instruction for the pack: one heading + particulars per line. Each line prints in document 00 as
section F for the client to confirm, unless its *print* box is unticked; the lines travel in
`Company Particulars (COMPANY).json` to Part 2. The **internal notes** box below it is saved with the
intake but never printed and never written to the particulars file.

---

## House style

Every document the system produces is **Times New Roman, body text justified**
(Joey, 29 Oct 2026). `tools/apply_house_style.py` enforces it on any Word template (fonts in
runs, styles, headers and footers; justification on body paragraphs outside tables, leaving
centred / right-aligned lines alone) and the generator's from-scratch builders (`para()`,
`cell()`) carry the font too. Run it on any template you add or receive before it goes into
the pack. The share certificates follow Joey's own certificate template and are not restyled.

---

## When something goes wrong

| Symptom | What's happening |
|---|---|
| Word says the document is read-only | You opened it from inside the zip. Extract first. |
| Word shows a yellow "Protected View" banner | Windows marks downloaded files. Click **Enable Editing**. |
| "This browser can't save straight to a folder" | *Generate to folder* needs Chrome or Edge. Use the zip button instead. |
| A `«Marker»` is visible in a document | A field didn't merge. Don't send it — flag it. |
| Your saved intakes vanished | History lives in one browser on one machine and is wiped by clearing browsing data. It also doesn't follow the form if the file is moved or renamed. |
| The form won't generate | It needs a company name, at least one director, and at least one shareholder. |

---

## Known limitations

Real, current, and worth knowing before they surprise you.

- **Saved intakes are browser-local.** One browser, one machine. Jon and Maryann can't see yours.
- **The 25% boundary is treated differently by the two engines.** The intake form treats a
  shareholder at *exactly* 25% as registrable; the Claude skill currently requires *more than*
  25%. For a holder at exactly 25% the form issues a RORC notice and the skill does not. The form
  matches the house rule. **If a shareholding lands on exactly 25%, use the form.**
- **Form 45 items (ba) and (bb) are not struck automatically.** Every director — the nominee
  included — gets a Form 45 in document 02. The prescribed form carries two starred items
  that apply only to some signers: (ba) nominee director provided by a registered CSP, and
  (bb) Employment Pass holder with MOM permission. The signer deletes whichever does not
  apply; the generator does not yet do it for them.
- **Multi-code SSIC renders on one line.** The data is correct; the line break isn't.
- **Documents 09–12 are intake-form-only** (share certificates and the three registers).
- **Control-based registrable controllers aren't detected** — only shareholding is tested.

---

## Client data and this repository

No live client data belongs in git. Two rules keep it that way.

**The SP intake sheet is not committed.** `Templates/pack-sp/SP Incorp Data.xlsx` is the working
sheet and holds real sole-proprietorship clients — names, FIN and passport numbers, residential
addresses, contact details. It is listed in `.gitignore` and stays on your machine only. What is
committed in its place is `SP Incorp Data (sample).xlsx`: same sheet name, same eleven columns,
six invented rows. `run_from_sheet.py` falls back to the sample when the live sheet is absent, so
a fresh clone runs without it.

**Templates carry placeholder identities, never real ones.** Where a name, ID or address is baked
into a template rather than merged in — Form 45's address / NRIC / nationality block, and the two
retired SP templates — the value is a placeholder (`1 TEMPLATE STREET SINGAPORE 000000`,
`S0000000A`, `SAMPLE BUSINESS NAME`, `SAMPLE OWNER NAME`). The generator overwrites all of them
from the intake, and `harness_test.js` asserts none survives into a generated document. If you
edit a template by hand, clear your test client out of it before committing.

The exception is the firm's own secretary directory — Loo Yun Haw and Yeo Shining's particulars
are functional data the generator needs, and they are committed deliberately.

Client output in `Generated/` is git-ignored, as are `_to_delete/` and the dated backup snapshots.

---

*Questions on how it's built, or on changing it: see `ARCHITECTURE.md`. For what changed and
when: see `CHANGELOG.md`.*
