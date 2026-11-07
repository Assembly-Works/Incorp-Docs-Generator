#!/usr/bin/env python3
"""Patch (7 Nov 2026, Joey): two register workbooks — the Register of Share Certificates on its own,
and one Company Registers workbook for RORC / ROND / RONS / directors' shareholdings (+ COMPANY, HISTORY);
no Register of Members / Directors & Secretaries (ACRA's); no 00A (folded into 00 + a reminder).
Runs on the output of patch_trial.py."""
import sys
SRC, DST = sys.argv[1], sys.argv[2]
s = open(SRC, encoding="utf-8").read()
def rep(old, new, n=1):
    global s
    c = s.count(old)
    if c != n: raise SystemExit(f"expected {n} match, found {c}: {old[:90]!r}")
    s = s.replace(old, new)

# ── 1. loadRegister: aux sheets remember their zip; auxOnly mode for the Company Registers file ──
rep("""async function loadRegister(buf){
  const zip=await JSZip.loadAsync(buf);""",
"""async function loadRegister(buf,opts){
  opts=opts||{};
  const zip=await JSZip.loadAsync(buf);""")
aux_block = """  const auxOf=async want=>{
    const sh=sheets.find(s=>normHead(s.name)===normHead(want)); if(!sh)return null;
    const d2=await readSheet(sh); if(!d2)return null;
    const g=gridOf(d2); if(!g.length)return null;
    const hdr=(g[0].cells||[]).map(c=>c?String(c.v):"");
    const body=g.slice(1).map(r=>hdr.map((h,i)=>{
      const c=r.cells[i]; if(c==null)return "";
      return c.kind==="n"?(/date|birth/i.test(h)?fmtIso(fromSerial(c.v)):String(c.v)):String(c.v);
    })).filter(r=>r.some(v=>String(v).trim()!==""));
    /* doc and path come back too: these sheets are written to now, not only read */
    return {path:sh.path,name:sh.name,doc:d2,headers:hdr,rows:body,dirty:false};
  };
  const book={company:await auxOf("COMPANY"),controllers:await auxOf("CONTROLLERS"),
              nd:await auxOf("NOMINEE DIRECTORS"),ns:await auxOf("NOMINEE SHAREHOLDERS"),
              rds:await auxOf("DIRECTORS SHAREHOLDINGS"),
              history:await auxOf("HISTORY")};
"""
assert s.count(aux_block) == 1
s = s.replace(aux_block, """  const book=await readAux();
""")
rep("""  let doc=null,grid=null;
  if(target){ doc=await readSheet(target); grid=gridOf(doc); }""",
"""  /* the particulars sheets — the Company Registers workbook, or (older books) the same
     workbook as the certificates. Read as text and handed back verbatim; doc, path and zip
     come back too because these sheets are written to surgically. */
  const auxOf=async want=>{
    const sh=sheets.find(s=>normHead(s.name)===normHead(want)); if(!sh)return null;
    const d2=await readSheet(sh); if(!d2)return null;
    const g=gridOf(d2); if(!g.length)return null;
    const hdr=(g[0].cells||[]).map(c=>c?String(c.v):"");
    const body=g.slice(1).map(r=>hdr.map((h,i)=>{
      const c=r.cells[i]; if(c==null)return "";
      return c.kind==="n"?(/date|birth/i.test(h)?fmtIso(fromSerial(c.v)):String(c.v)):String(c.v);
    })).filter(r=>r.some(v=>String(v).trim()!==""));
    return {path:sh.path,name:sh.name,doc:d2,zip:zip,headers:hdr,rows:body,dirty:false};
  };
  const readAux=async()=>({company:await auxOf("COMPANY"),controllers:await auxOf("CONTROLLERS"),
              nd:await auxOf("NOMINEE DIRECTORS"),ns:await auxOf("NOMINEE SHAREHOLDERS"),
              rds:await auxOf("DIRECTORS SHAREHOLDINGS"),history:await auxOf("HISTORY")});
  if(opts.auxOnly){ const book=await readAux(); return {zip:zip,book:book,isCompanyBook:!!(book.controllers||book.history||book.company)}; }

  let doc=null,grid=null;
  if(target){ doc=await readSheet(target); grid=gridOf(doc); }""")
rep("""  return {zip:zip,sheetPath:target.path,sheetDoc:doc,headers:headers,idx:idx,rows:rows,
          statuses:statuses||RSC_STATUSES,sheetName:target.name,book:book,
          company:rows[0].vals.company,uen:rows[0].vals.uen,fileName:""};""",
"""  /* an older combined book carries the particulars sheets beside the certificates;
     it is split into the two workbooks the first time it is written out */
  const legacyCombined=!!(book.controllers||book.history||book.nd||book.ns);
  return {zip:zip,sheetPath:target.path,sheetDoc:doc,headers:headers,idx:idx,rows:rows,
          statuses:statuses||RSC_STATUSES,sheetName:target.name,book:book,legacyCombined:legacyCombined,
          company:rows[0].vals.company,uen:rows[0].vals.uen,fileName:""};""")
rep("""  state.zip.file(sh.path,new XMLSerializer().serializeToString(doc));
  return true;
}
function commitAuxSheets(state){""",
"""  (sh.zip||state.zip).file(sh.path,new XMLSerializer().serializeToString(doc));
  return true;
}
function commitAuxSheets(state){""")

# ── 2. freshBook builds either half ─────────────────────────────────────────
rep("""async function freshBook(){
  const d=S.upgrade?JSON.parse(JSON.stringify(S.upgrade)):dataFromBook();""",
"""async function freshBook(which){
  const d=S.upgrade?JSON.parse(JSON.stringify(S.upgrade)):dataFromBook();""")
rep("""        .concat(rows.map(r=>spec.headers.map((h,i)=>({v:String(r[i]==null?"":r[i]),t:"s"}))))});
  }
  return buildXlsx(sheets);
}""",
"""        .concat(rows.map(r=>spec.headers.map((h,i)=>({v:String(r[i]==null?"":r[i]),t:"s"}))))});
  }
  if(which==="share")return buildXlsx(sheets.slice(0,2));
  if(which==="company")return buildXlsx(sheets.slice(2));
  return buildXlsx(sheets);
}""")

# ── 3. generate(): two files out ────────────────────────────────────────────
rep("""    if(S.dirty||S.moves.length){
      let reg;
      /* A book being set up, or an old two-sheet workbook being brought up to
         date, is written whole. Anything else is edited in place so the team's
         own formatting, columns and sheets survive — including a book that
         predates the HISTORY sheet, which has to be rebuilt once to gain it. */
      if(S.fresh||S.upgrade||!commitAuxSheets(S)){ reg=await freshBook(); }
      else{
        try{ reg=await commitRegister(S); }
        catch(e){ if(String(e.message)!=="FRESH")throw e; reg=await rebuildRegister(S); }
      }
      /* The register keeps the name it arrived with, so saving it back into the
         company's folder replaces the live copy rather than sitting beside it.
         The superseded rows are still in the file, and OneDrive keeps the
         previous version if it ever has to be rolled back. */
      root.push({name:S.fileName||`07 - Company Registers (${safe}).xlsx`,
        blob:new Blob([reg],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"})});
    }""",
"""    if(S.dirty||S.moves.length){
      /* Two workbooks (Joey, 7 Nov 2026): the Register of Share Certificates on its own,
         and the Company Registers (RORC, ROND, RONS, directors' shareholdings, COMPANY,
         HISTORY). A book being set up is written whole; an old combined book is split the
         first time it is written; anything else is edited in place so the team's own
         formatting, columns and extra sheets survive. */
      const xl="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
      const surgical=!(S.fresh||S.upgrade||S.legacyCombined);
      let reg;
      if(!surgical){ reg=await freshBook("share"); }
      else{
        try{ reg=await commitRegister(S); }
        catch(e){ if(String(e.message)!=="FRESH")throw e; reg=await rebuildRegister(S); }
      }
      if(S.legacyCombined&&S.fileName&&/Company Registers/i.test(S.fileName))S.fileName=`07 - Register of Share Certificates (${safe}).xlsx`;
      root.push({name:S.fileName||`07 - Register of Share Certificates (${safe}).xlsx`,blob:new Blob([reg],{type:xl})});
      const haveAux=!!(S.book&&(S.book.controllers||S.book.history||S.book.company));
      if(!surgical){
        if(haveAux||S.fresh||S.upgrade)root.push({name:S.bookName||`07A - Company Registers (${safe}).xlsx`,blob:await freshBook("company").then(b=>new Blob([b],{type:xl}))});
      }else if(S.zip2){
        const ok=commitAuxSheets(S);
        const comp=ok?await S.zip2.generateAsync({type:"uint8array",platform:"UNIX",compression:"DEFLATE"}):await freshBook("company");
        root.push({name:S.bookName||`07A - Company Registers (${safe}).xlsx`,blob:new Blob([comp],{type:xl})});
      }else if(haveAux){
        root.push({name:S.bookName||`07A - Company Registers (${safe}).xlsx`,blob:await freshBook("company").then(b=>new Blob([b],{type:xl}))});
      }else{
        window.__bookNote="The Company Registers workbook was not opened, so it was not rewritten — drop it together with the share register to update RORC / ROND / RONS and the directors' shareholdings.";
      }
    }""")
rep("""    S.fileName=`07 - Company Registers (${sani(name).toUpperCase()}).xlsx`;""",
"""    S.fileName=`07 - Register of Share Certificates (${sani(name).toUpperCase()}).xlsx`;
    S.bookName=`07A - Company Registers (${sani(name).toUpperCase()}).xlsx`;""")
rep("""    const book=rec.book||`07 - Company Registers (${sani(rec.name||"").toUpperCase()}).xlsx`;""",
"""    const book=rec.book||`07 - Register of Share Certificates (${sani(rec.name||"").toUpperCase()}).xlsx`;""")
rep("""        `Its registers are already made. Open <span class="mono">${esc2(book)}</span> from the `+""",
"""        `Its registers are already made. Open <span class="mono">${esc2(book)}</span> (and the Company Registers workbook beside it) from the `+""")

# ── 4. loading: one or two files, in any order ───────────────────────────────
rep("""async function onFile(file){
  say("");
  try{
    S=await loadRegister(await file.arrayBuffer());
    S.fileName=file.name; S.history=[]; S.moves=[]; S.dirty=false;""",
"""let PENDING_AUX=null;
async function onFiles(files){
  const list=Array.from(files||[]).filter(f=>/\\.xlsx$/i.test(f.name));
  if(!list.length){ say("<b>Drop the .xlsx register workbooks.</b>","err"); return; }
  /* the share register first (it defines the company), then the company registers */
  const probed=[];
  for(const f of list){
    try{ const a=await loadRegister(await f.arrayBuffer(),{auxOnly:true}); probed.push({f,aux:a}); }
    catch(e){ say("<b>Could not read "+esc2(f.name)+".</b> "+esc2(e.message||e),"err"); return; }
  }
  /* a workbook with certificate rows is the share register; one with only the particulars sheets is the company registers */
  const shares=[], comps=[];
  for(const p of probed){ try{ await loadRegister(await p.f.arrayBuffer()); shares.push(p.f); }catch(e){ if(p.aux.isCompanyBook)comps.push(p); else { say("<b>"+esc2(p.f.name)+"</b> is neither a Register of Share Certificates nor a Company Registers workbook.","err"); return; } } }
  for(const f of shares)await onFile(f);
  for(const p of comps){
    if(!S){ PENDING_AUX={zip:p.aux.zip,book:p.aux.book,name:p.f.name}; say("<b>"+esc2(p.f.name)+" is ready</b> — now drop the Register of Share Certificates for the same company.","info"); continue; }
    attachCompanyBook(p.aux.zip,p.aux.book,p.f.name);
  }
}
function attachCompanyBook(zip,book,name){
  S.zip2=zip; S.bookName=name;
  const b=S.book||{}; Object.keys(book).forEach(k=>{ if(book[k])b[k]=book[k]; }); S.book=b;
  S.legacyCombined=false;
  S.regs=new Set(availableRegisters());
  say(`<b>${esc2(name)} attached.</b> RORC, ROND, RONS and the directors' shareholdings will be written up with the certificates.`,"ok");
  render();
}
async function onFile(file){
  say("");
  try{
    S=await loadRegister(await file.arrayBuffer());
    S.fileName=file.name; S.history=[]; S.moves=[]; S.dirty=false;
    if(PENDING_AUX){ const pa=PENDING_AUX; PENDING_AUX=null; S.zip2=pa.zip; S.bookName=pa.name; const b=S.book||{}; Object.keys(pa.book).forEach(k=>{ if(pa.book[k])b[k]=pa.book[k]; }); S.book=b; S.legacyCombined=false; }""")
rep("""    if(virgin)say("This register has never been moved, so every certificate is ticked "+
      "below as a first issue. Untick any you have already printed.","info");
    render();""",
"""    if(virgin)say("This register has never been moved, so every certificate is ticked "+
      "below as a first issue. Untick any you have already printed.","info");
    if(S.legacyCombined)say("<b>This is an older combined workbook.</b> When you generate, it is written out as two files: the Register of Share Certificates and the Company Registers (RORC, ROND, RONS, directors' shareholdings). Keep both in the client folder from then on.","info");
    else if(!S.zip2&&!(S.book&&S.book.controllers))say("Drop the <b>Company Registers</b> workbook too if this case should update RORC / ROND / RONS or the directors' shareholdings.","info");
    render();""")
rep("""  $("file").addEventListener("change",e=>{ if(e.target.files[0])onFile(e.target.files[0]); });""",
"""  $("file").addEventListener("change",e=>{ if(e.target.files.length)onFiles(e.target.files); e.target.value=""; });""")
rep("""    if(e.dataTransfer.files[0])onFile(e.dataTransfer.files[0]);});""",
"""    if(e.dataTransfer.files.length)onFiles(e.dataTransfer.files);});""")
rep("""  <input id="file" type="file" accept=".xlsx" style="display:none">""",
"""  <input id="file" type="file" accept=".xlsx" multiple style="display:none">""")
rep("""  <p>A company already set up — drop its <b>Company Registers (COMPANY).xlsx</b> here to record a""",
"""  <p>A company already set up — drop its <b>Register of Share Certificates</b> and <b>Company Registers</b> workbooks here (both, in any order) to record a""")

# ── 5. no 15 / 16 ───────────────────────────────────────────────────────────
rep("""      const dd=S.incData, incF=dd.company.reg_date_fmt||"";
      const members=membersFromRows(dd);
      const officers=(dd.directors||[]).filter(x=>x.name).map(x=>({name:x.name,position:"Director",id_no:x.id_no,nationality:x.nationality,address:x.address,appointed:incF}));
      const nd0=dd.nominee_director||{}; if(nd0.required&&nd0.name&&!officers.some(o=>sameHolder(o.name,nd0.name)))officers.push({name:nd0.name,position:"Director (nominee)",id_no:nd0.id_no,nationality:nd0.nationality,address:nd0.address,appointed:incF});
      (dd.officers||[]).filter(o=>o.name&&/chief executive/i.test(o.position||"")).forEach(o=>officers.push({name:o.name,position:"Chief Executive Officer",id_no:o.id_no,nationality:o.nationality,address:o.address,appointed:incF}));
      if(dd.secretary&&dd.secretary.name)officers.push({name:dd.secretary.name,position:"Secretary",id_no:dd.secretary.id_no,nationality:dd.secretary.nationality,address:dd.secretary.address,appointed:incF});
      const dBook=Object.assign({},dataFromBook(),{members,officers_all:officers});
      files.push({name:`15 - Register of Members (${safe}).docx`,blob:new Blob([await buildROM(dBook,"")],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
      files.push({name:`16 - Register of Directors and Secretaries (${safe}).docx`,blob:new Blob([await buildRODS(dBook,"")],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
    }
    if(!S.fresh&&S.moves.length){
      const dBook=Object.assign({},dataFromBook(),{members:membersFromRows()});
      files.push({name:`Register of Members (${safe}).docx`,blob:new Blob([await buildROM(dBook,"")],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
    }""",
"""      /* no Register of Members / Directors & Secretaries: for a private company those are
         ACRA's electronic registers and are downloaded from BizFile (Joey, 7 Nov 2026) */
    }""")

# ── 6. 00A folded into 00 ───────────────────────────────────────────────────
rep("""    add(`00A - BizFile Keying Sheet (${safe}).docx`,await buildKeyingSheet(d,ref));
    manifest.push({name:`00A - BizFile Keying Sheet (${safe}).docx`,note:"internal — every field as it is to be keyed, incl. paid-up, the secretary line and the RORC / ROND / RONS central lodgement"});""",
"""    /* 00A (keying sheet) withdrawn 7 Nov 2026 — 00 carries issued + paid-up, the controllers'
       email / contact, and the keying reminders are shown here after generation */""")
rep("""    ["Total number of shares",c.total_shares?nfmt(c.total_shares):""],
    ["Class(es) of shares",classes.join(", ")],
    ["Total paid-up capital",totalText]
  ])+gap();""",
"""    ["Total number of shares",c.total_shares?nfmt(c.total_shares):""],
    ["Class(es) of shares",classes.join(", ")],
    ["Total issued share capital",totalText],
    ["Total paid-up share capital",totalText]
  ])+gap();""")
rep("""      ["Date of birth",iso(x.dob)],
      ["Residential / registered office address",x.address]
    ])+para("",{after:80});
  });
  body+=sub("Control other than by shareholding — please answer")+kvTable([""",
"""      ["Date of birth",iso(x.dob)],
      ["Residential / registered office address",x.address],
      ["Email address",x.email],
      ["Contact number",x.contact]
    ])+para("",{after:80});
  });
  body+=sub("Control other than by shareholding — please answer")+kvTable([""")
rep("""    status.innerHTML=`<span style="color:#1f7a4d;font-weight:700">✓ Generated ${manifest.length} documents</span> &nbsp;${where}`""",
"""    status.innerHTML=`<span style="color:#1f7a4d;font-weight:700">✓ Generated ${manifest.length} documents</span> &nbsp;${where}`
      +`<br><span class="meta">When keying BizFile from the signed 00: issued <b>and</b> paid-up capital are two inputs (paid-up defaults to 0.00); the secretary must appear in Position Holders; the controller${(d.controllers||[]).length===1?"":"s"}' particulars incl. email and phone go to the central RORC register at incorporation${(d.nominee_director||{}).required?", and the nominee director's to the central ROND":""}.</span>`""")
rep("""Reference no. assigned automatically · confirmation, keying sheet and consents — 00, 00A, 01–04 and 06 (the resolution follows incorporation)</span>""",
"""Reference no. assigned automatically · confirmation and consents — 00, 01–04 and 06 (the resolution follows incorporation)</span>""")
rep("""      <span>First Directors' Resolution, register book, registers, certificates, s165 and nominee notices</span></button>""",
"""      <span>First Directors' Resolution, share register, company registers, certificates, s165 and nominee notices</span></button>""")
rep("""    say(`<b>${esc2(name)} — UEN ${esc2(uen)}.</b> The First Directors' Resolution (05), the register book, the registers `+
        `(including the s164 register of directors' shareholdings), all ${S.rows.length} first certificates, the section 165 notice for each `+""",
"""    say(`<b>${esc2(name)} — UEN ${esc2(uen)}.</b> The First Directors' Resolution (05), the Register of Share Certificates, the Company Registers workbook `+
        `(RORC, ROND, RONS, directors' shareholdings) with their printed registers, all ${S.rows.length} first certificates, the section 165 notice for each `+""")

open(DST, "w", encoding="utf-8").write(s)
print("patched", len(s))
