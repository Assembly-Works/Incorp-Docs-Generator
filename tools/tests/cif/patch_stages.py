#!/usr/bin/env python3
"""Patch (4 Nov 2026, Joey): the resolutions are passed AFTER incorporation.
Part 1 = KYC + confirmation + consents (00-04, 06). Part 2 set-up run = 05 Resolutions +
register book + registers + certificates, in one go. Runs on the output of patch_cif.py."""
import sys
SRC, DST = sys.argv[1], sys.argv[2]
s = open(SRC, encoding="utf-8").read()
def rep(old, new, n=1):
    global s
    c = s.count(old)
    if c != n: raise SystemExit(f"expected {n} match, found {c}: {old[:90]!r}")
    s = s.replace(old, new)

# 1. factor the merge-value block out of generatePack so Part 2 can build the resolutions
a = s.index("    const nd=d.nominee_director||{};\n    const nomineeReq=!!(nd.name||nd.required);")
b = s.index("    const out=new JSZip();\n    const safe=sani(d.company.name);")
block = s[a:b]
assert "const genDate=fmtIso(new Date().toISOString().slice(0,10));" in block
fn_body = block.replace("    const genDate=fmtIso(new Date().toISOString().slice(0,10));",
                        "    genDate=genDate||fmtIso(new Date().toISOString().slice(0,10));")
mergeBase = ("/* Everything the templates are merged from, computed once from the collected\n"
             "   intake. Shared by Part 1's pack and by Part 2's resolutions, so the two can\n"
             "   never disagree on a signatory, a shareholding or the secretary's particulars. */\n"
             "function mergeBase(d,genDate){\n" + fn_body +
             "    return {nd,nomineeReq,dirNames,shs,totalShares,dirList,genDate,nomName,engSigner,resoSigs,sec,secName,secDir,hasAppointments,base};\n}\n")
s = s[:a] + ("    const genDate=fmtIso(new Date().toISOString().slice(0,10));\n"
             "    const {nd,nomineeReq,shs,totalShares,dirList,nomName,engSigner,resoSigs,sec,hasAppointments,base}=mergeBase(d,genDate);\n") + s[b:]
rep("async function generatePack(toFolder){\n  let dirHandle=null;", mergeBase + "async function generatePack(toFolder){\n  let dirHandle=null;")

# 2. Part 1 no longer produces the resolutions or the pre-printed registers
rep("""    for(const spec of PACK){
      if(spec.nomineeOnly&&!nomineeReq)continue;
      const b64=T[spec.file];""",
"""    for(const spec of PACK){
      if(spec.nomineeOnly&&!nomineeReq)continue;
      /* The three resolutions are passed by the company, so they are produced on
         the "After incorporation" tab once the UEN is in (Joey, 4 Nov 2026). */
      if(spec.group==="resolutions")continue;
      const b64=T[spec.file];""")
rep("""    await emit(`05 - Resolutions (${safe}).docx`,parts.resolutions,
               "First Directors' Resolution · Director's Resolution · Member's Resolution");
    await emit(`06 - RORC Notices (${safe}).docx`,parts.rorc,notes.rorc);
""",
"""    /* 05 - Resolutions is produced after incorporation, with 07-10 — see Part 2 */
    await emit(`06 - RORC Notices (${safe}).docx`,parts.rorc,notes.rorc);
""")
rep("""    if(window.AW_PREPRINT){
      const pre=await window.AW_PREPRINT(d,ref);
      for(const f of pre){ add(f.name,f.bytes); manifest.push({name:f.name,note:f.note||""}); }
      if(pre.length)unfilled.push("Company_UEN","Date_of_Incorporation");
    }""",
"""    /* Pre-printing the registers and certificates here (27 Oct 2026) was withdrawn on
       4 Nov 2026: Joey's sequence is KYC -> confirm particulars (00) + consents -> lodge ->
       then resolutions, registers and certificates together in Part 2. AW_PREPRINT stays
       defined but is no longer called. */""")

# 3. the resolutions builder, callable from Part 2 with the UEN and date in
rep("window.generatePack=generatePack;",
"""window.generatePack=generatePack;
/* 05 - Resolutions, built after incorporation from the same intake Part 1 collected,
   with the real UEN and incorporation date. Returns {bytes, unfilled}. */
window.AW_RESOLUTIONS=async function(data){
  const T=window.TEMPLATES;
  const d=JSON.parse(JSON.stringify(data));
  d.company.reg_date_fmt=fmtIso(d.company.reg_date);
  const genDate=d.company.reg_date_fmt||fmtIso(new Date().toISOString().slice(0,10));
  const {shs,totalShares,resoSigs,hasAppointments,base}=mergeBase(d,genDate);
  const unfilled=[], parts=[];
  for(const spec of PACK){
    if(spec.group!=="resolutions")continue;
    const b64=T[spec.file]; if(!b64){console.warn("missing template: "+spec.file);continue;}
    const vals=spec.signatories?{...base,Director_Name_List:join(resoSigs)}:base;
    const memberNames=shs.map(s=>s.name).filter(Boolean);
    const sigs=spec.signatories?resoSigs:(spec.memberSigs?memberNames:null);
    const marker=spec.memberSigs?"Shareholder_Name":"Director_Name";
    const rows=spec.allottees?allotteeRows(shs,totalShares,base.Paid_Up_Capital_Amount,d.company.paid_up_currency):null;
    const r=await withBlanks(b64,vals);
    unfilled.push(...r.blanked.filter(m=>!(spec.id==="firstdir"&&!hasAppointments&&/^Officer_Appointment_/.test(m))));
    const bytes=await mergeDocx(b64,{},gm(r.vals),undefined,sigs||null,rows||null,marker,false,spec.id==="firstdir"&&!hasAppointments);
    unfilled.push(...(await unfilledMarkers(bytes)));
    parts.push(bytes);
  }
  if(!parts.length)return null;
  return {bytes:parts.length===1?parts[0]:await combineDocx(parts),unfilled:[...new Set(unfilled)].sort()};
};""")

# 4. Part 2 set-up run writes 05 with the registers and certificates
rep("""    /* the statutory registers, printed from the book's own sheets */
    if(S.regs&&S.regs.size){""",
"""    /* the resolutions — passed once the company exists, so they come out of the
       set-up run beside the registers and the first certificates (Joey, 4 Nov 2026) */
    if(S.fresh&&S.incData&&window.AW_RESOLUTIONS){
      const reso=await window.AW_RESOLUTIONS(S.incData);
      if(reso){
        files.push({name:`05 - Resolutions (${safe}).docx`,
          blob:new Blob([reso.bytes],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
        if(reso.unfilled.length)S.resoUnfilled=reso.unfilled;
      }
    }
    /* the statutory registers, printed from the book's own sheets */
    if(S.regs&&S.regs.size){""")
rep("""    say(`<b>${esc2(name)} — UEN ${esc2(uen)}.</b> The register book, the registers and all `+
        `${S.rows.length} first certificates are ready. Nothing is written until you generate.`,"ok");""",
"""    say(`<b>${esc2(name)} — UEN ${esc2(uen)}.</b> The resolutions (05), the register book, the registers and all `+
        `${S.rows.length} first certificates are ready — one run writes them together. The First Directors' Resolution `+
        `is dated ${esc2(fmtIso(inc))}; the Director's and Member's Resolutions carry a date line to complete by hand. `+
        `Nothing is written until you generate.`,"ok");""")

# 5. wording
rep("""  <p>Two halves of one job. Key the details in once and the whole pack — signing documents, registers and first certificates — comes out together, UEN left blank; once ACRA is through, this tab builds the live register book and reissues the registers and certificates with the UEN.</p>""",
"""  <p>Two halves of one job, in the order the law runs. Before incorporation: KYC, the confirmation of particulars the client signs, and the consents ACRA needs (00–04, with the RORC notices). After the UEN is through: the resolutions, the live register book, the registers and the first share certificates, all from one run.</p>""")
rep("""      <span>Intake, engagement letter, Form 45, resolutions, RORC notices</span></button>""",
"""      <span>KYC, confirmation of particulars, engagement letter, Form 45 / 45B, RORC notices</span></button>""")
rep("""      <span>Register book, all four registers, share certificates</span></button>""",
"""      <span>Resolutions, register book, registers, share certificates</span></button>""")
rep("""Reference no. assigned automatically · the signing pack, documents 00 to 06</span>""",
"""Reference no. assigned automatically · confirmation and consents, documents 00–04 and 06 (the resolutions follow incorporation)</span>""")
rep("""  <h2>Bring the intake across</h2>
  <p class="sub">A company being set up for the first time. Everything keyed on the
     "Before incorporation" tab comes over as it stands — the only things asked for again are
     the two ACRA decides.</p>""",
"""  <h2>Bring the intake across</h2>
  <p class="sub">A company just incorporated. Everything keyed on the
     "Before incorporation" tab comes over as it stands — the only things asked for again are
     the two ACRA decides. One run then writes the resolutions, the register book, the registers
     and the first share certificates together.</p>""")

# 6. process strip: the signed confirmation is a step of its own; labels follow the new order
rep("""  {k:"pack",  t:"Pack generated",      d:r=>["pack","incorporated"].includes(r.status), hint:"Documents 00–06 + pre-printed registers written to the client folder"},""",
"""  {k:"pack",  t:"Confirmation & consents out", d:r=>["pack","incorporated"].includes(r.status), hint:"Documents 00–04 and 06 written to the client folder for signing"},
  {k:"signed",t:"Particulars confirmed (signed)", d:r=>!!(r.confirmed),                  hint:"Document 00 and the consents signed back — lodge with ACRA only after this", manual:true, after:"pack"},""")
rep("""  {k:"regs",  t:"Registers & certificates issued", d:r=>r.status==="incorporated",     hint:"Register book 07, registers 08–10 and share certificates written in Part 2"},""",
"""  {k:"regs",  t:"Resolutions, registers & certificates issued", d:r=>r.status==="incorporated", hint:"05 Resolutions, register book 07, registers 08–10 and the share certificates — one Part 2 run"},""")
rep("""  if(k==="crmuen"){""",
"""  if(k==="signed"){ const by=prompt("Document 00 (Confirmation of Particulars) and the consents are signed back — confirmed by whom?"); if(!by)return; AW_REGISTER.meta({confirmed:{by,at:new Date().toISOString()}}); renderProgress(); return; }
  if(k==="crmuen"){""")

open(DST, "w", encoding="utf-8").write(s)
print("patched", len(s))
