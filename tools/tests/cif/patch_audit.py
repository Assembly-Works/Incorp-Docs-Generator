#!/usr/bin/env python3
"""Patch (6 Nov 2026) — the audit fixes Joey approved:
 1  no second allotment of the subscriber shares: 05 = FDRIW only at incorporation, with new items
    (subscriber shares + certificates, ratification of pre-incorporation documents, s165 note)
 3  Form 45B: item 2 (s171(1AA) limbs, public companies) struck through for a private company
 4  s171(1E) guard: a sole director cannot be the secretary
 5  ROND notice (s386AL) and RONS notice (s386ALB) — new documents 13 / 14 in the set-up run
 6  Register of Directors' Shareholdings (s164) — new sheet in the book, printed as 12
 7  RORC register: email address and contact number columns
13  00A - BizFile Keying Sheet with the Part 1 pack
14  s165 notice also for a non-director CEO who holds shares
12  "KYC evidence & screening approved" tick in the process strip
Runs on the output of patch_dsn.py."""
import sys, base64
SRC, DST = sys.argv[1], sys.argv[2]
s = open(SRC, encoding="utf-8").read()
def rep(old, new, n=1):
    global s
    c = s.count(old)
    if c != n: raise SystemExit(f"expected {n} match, found {c}: {old[:90]!r}")
    s = s.replace(old, new)

# ── 1. the FDRIW template with the three new items ───────────────────────────
e_old_start = s.index('"E - First Directors\' Resolution.docx": "')
e_val_start = e_old_start + len('"E - First Directors\' Resolution.docx": "')
e_val_end = s.index('"', e_val_start)
new_e = base64.b64encode(open("tpl/E2 - First Directors' Resolution.docx", "rb").read()).decode()
s = s[:e_val_start] + new_e + s[e_val_end:]

# the pack remembers the date its documents were dated, so the ratification item can cite it
rep("""  markPack:function(ref,name){
    if(!currentId)autosave();
    if(!currentId)return null;
    return patch(currentId,{status:"pack",ref:ref,name:name||byId(currentId).name});
  },""",
"""  markPack:function(ref,name,packDate){
    if(!currentId)autosave();
    if(!currentId)return null;
    return patch(currentId,{status:"pack",ref:ref,name:name||byId(currentId).name,pack_date:packDate||""});
  },""")
rep("""  data:function(id){ const r=byId(id); return r?r.data:null; },""",
"""  data:function(id){ const r=byId(id); if(!r||!r.data)return null; return Object.assign({},r.data,{pack_date:r.data.pack_date||r.pack_date||""}); },""")
rep("""    const stamped=window.AW_REGISTER?window.AW_REGISTER.markPack(ref,d.company.name):null;""",
"""    const stamped=window.AW_REGISTER?window.AW_REGISTER.markPack(ref,d.company.name,genDate):null;""")
rep("""    const particulars={
      kind:"aw-incorp-particulars", schema:3, ref:ref,""",
"""    d.pack_date=genDate;   /* the date the engagement letter, NDA and RORC notices carry */
    const particulars={
      kind:"aw-incorp-particulars", schema:3, ref:ref,""")

# AW_RESOLUTIONS: FDRIW only, with the item numbers and the new merge values
rep("""  const {shs,totalShares,resoSigs,hasAppointments,base}=mergeBase(d,genDate);
  const unfilled=[], parts=[];
  for(const spec of PACK){
    if(spec.group!=="resolutions")continue;""",
"""  const {shs,totalShares,resoSigs,hasAppointments,base,nomineeReq}=mergeBase(d,genDate);
  /* Subscriber shares are a deemed allotment (s63(3)) — no allotment resolution, no
     member's approval under s161, no return. So at incorporation 05 is the First
     Directors' Resolution alone; G and H stay for a genuine later allotment. */
  const n0=hasAppointments?7:6;
  const certs=(shs||[]).length?`001${shs.length>1?"–"+certNo(shs.length):""}`:"—";
  const preDocs=[`the Engagement Letter with Assembly Works (Pte. Ltd.) dated ${d.pack_date||"____________"}`]
    .concat(nomineeReq?[`the Nominee Director Agreement dated ${d.pack_date||"____________"}`]:[])
    .concat((d.controllers||[]).some(c=>c.name)?[`the notice(s) under section 386AG(2) of the Companies Act 1967 issued to the registrable controller(s) of the Company dated ${d.pack_date||"____________"}`]:[]);
  const money=v=>{const n=parseFloat(String(v==null?"":v).replace(/[,\s]/g,""));return isFinite(n)?n.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2}):String(v||"");};
  Object.assign(base,{Item_Shares:String(n0+1),Item_PreInc:String(n0+2),Item_S165:String(n0+3),
    Shares_Allotted:nfmt(totalShares),Paid_Up_Capital_Amount:money(base.Paid_Up_Capital_Amount),
    Certificate_Numbers:certs,Pre_Incorporation_Documents:join(preDocs)});
  const unfilled=[], parts=[];
  for(const spec of PACK){
    if(spec.id!=="firstdir")continue;""")

# ── 3. Form 45B: strike item 2 for a private company ────────────────────────
rep("""    for(const spec of PACK){
      if(spec.nomineeOnly&&!nomineeReq)continue;
      /* The three resolutions are passed by the company, so they are produced on""",
"""    /* Form 45B item 2 — the s171(1AA) qualification limbs — is for public companies
       (and private companies directed under s171(1AB)). The prescribed form says
       "delete where inapplicable", so for a private company the item is struck
       through rather than left standing as if one limb applied. */
    const strikeSecretaryLimbs=async bytes=>{
      const zip=await JSZip.loadAsync(bytes);
      const xml=await zip.file("word/document.xml").async("string");
      const doc=new DOMParser().parseFromString(xml,"application/xml");
      const ps=Array.from(doc.getElementsByTagNameNS(WNS,"p"));
      const txt=p=>Array.from(p.getElementsByTagNameNS(WNS,"t")).map(t=>t.textContent).join("");
      let on=false;
      for(const p of ps){
        const t=txt(p).trim();
        if(/^†\\s*2\\./.test(t))on=true;
        else if(on&&/^3\\./.test(t))on=false;
        if(!on)continue;
        for(const r of Array.from(p.getElementsByTagNameNS(WNS,"r"))){
          let rpr=r.getElementsByTagNameNS(WNS,"rPr")[0];
          if(!rpr){ rpr=doc.createElementNS(WNS,"w:rPr"); r.insertBefore(rpr,r.firstChild); }
          if(!rpr.getElementsByTagNameNS(WNS,"strike").length)rpr.appendChild(doc.createElementNS(WNS,"w:strike"));
        }
      }
      zip.file("word/document.xml",new XMLSerializer().serializeToString(doc));
      return zip.generateAsync({type:"uint8array"});
    };
    for(const spec of PACK){
      if(spec.nomineeOnly&&!nomineeReq)continue;
      /* The three resolutions are passed by the company, so they are produced on""")
rep("""      const slot=spec.group||spec.id;
      parts[slot].push(bytes);""",
"""      const slot=spec.group||spec.id;
      parts[slot].push(spec.id==="form45b"?await strikeSecretaryLimbs(bytes):bytes);""")

# ── 4. s171(1E): a sole director must not be the secretary ──────────────────
rep("""  if(!d.shareholders.length){alert("Add at least one shareholder.");return;}""",
"""  if(!d.shareholders.length){alert("Add at least one shareholder.");return;}
  /* s171(1E): a company with one director cannot have that person as secretary. */
  {
    const nd0=d.nominee_director||{};
    const names=d.directors.map(x=>String(x.name||"").trim().toUpperCase()).filter(Boolean);
    if(nd0.required&&nd0.name&&!names.includes(nd0.name.trim().toUpperCase()))names.push(nd0.name.trim().toUpperCase());
    const secN=String((d.secretary||{}).name||"").trim().toUpperCase();
    if(names.length===1&&secN&&names[0]===secN){
      alert("Cannot generate — "+secN+" would be both the only director and the secretary.\\n\\n"+
        "Section 171(1E) of the Companies Act 1967: a sole director cannot act as, or be appointed, secretary. "+
        "Pick a different secretary in section 2, or add a second director.");
      return;
    }
  }""")
rep("""  else{b.className='banner warn';b.textContent='⚠ No local-resident director yet. Add a director with NRIC/FIN, or switch on the Nominee Director service (section 7).';}""",
"""  else{b.className='banner warn';b.textContent='⚠ No local-resident director yet. Add a director with NRIC/FIN, or switch on the Nominee Director service (section 7).';}
  /* s171(1E) — shown early, enforced at generation */
  try{
    const dn=dirs.map(r=>(r.querySelector('.d_name').value||'').trim().toUpperCase()).filter(Boolean);
    if(nd){const n=(el('nd_name').value||'').trim().toUpperCase(); if(n&&!dn.includes(n))dn.push(n);}
    const sp=el('secretary').value; const sn=(sp==='__manual__'?(el('sec_name').value||''):sp).trim().toUpperCase();
    if(dn.length===1&&sn&&dn[0]===sn){b.className='banner warn';b.textContent='⚠ '+sn+' would be the only director and also the secretary — section 171(1E) does not allow that. Choose another secretary or add a second director.';}
  }catch(e){}""")

# ── 7. RORC register: email + contact columns (appended, so r[9] stays "Date ceased") ──
rep("""  controllers:{sheet:"CONTROLLERS",widths:[6,30,13,20,44,22,20,16,22,16],
    headers:["No.","Full name","Type","Aliases","Residential / Registered office address",
             "Nationality / Jurisdiction","ID / UEN no.","Date of birth",
             "Date became controller","Date ceased"]},""",
"""  controllers:{sheet:"CONTROLLERS",widths:[6,30,13,20,44,22,20,16,22,16,30,20],
    headers:["No.","Full name","Type","Aliases","Residential / Registered office address",
             "Nationality / Jurisdiction","ID / UEN no.","Date of birth",
             "Date became controller","Date ceased","Email address","Contact number"]},
  /* s164 — directors' (and CEO's) shareholdings; written up from the s165 notices */
  rds:{sheet:"DIRECTORS SHAREHOLDINGS",widths:[6,30,14,16,14,36,22,40,20,20],
    headers:["No.","Director / CEO","Position","Class of shares","Shares held",
             "Nature of interest","Date acquired / changed","How it arose",
             "Notice received (s165)","Entered on"]},""")
rep("""    return [i+1,x.name||"",corp?"Corporate":"Individual",x.aliases||"—",x.address||"",
            x.nationality||"—",x.id_no||"",corp?"—":(dfmt(x.dob)||"—"),
            x.date_became||inc||"—",x.date_ceased||"—"];
  });""",
"""    return [i+1,x.name||"",corp?"Corporate":"Individual",x.aliases||"—",x.address||"",
            x.nationality||"—",x.id_no||"",corp?"—":(dfmt(x.dob)||"—"),
            x.date_became||inc||"—",x.date_ceased||"—",x.email||"",x.contact||""];
  });
  const rdsRows=rdsSeed(d,inc);""")
rep("""      return [String(i+1),x.name||"",corp?"Corporate":"Individual",x.aliases||"—",x.address||"",
              x.nationality||"—",x.id_no||"",corp?"—":(dfmt(x.dob)||"—"),
              x.date_became||inc||"—",x.date_ceased||"—"];});""",
"""      return [String(i+1),x.name||"",corp?"Corporate":"Individual",x.aliases||"—",x.address||"",
              x.nationality||"—",x.id_no||"",corp?"—":(dfmt(x.dob)||"—"),
              x.date_became||inc||"—",x.date_ceased||"—",x.email||"",x.contact||""];});""")
rep("""    rows.push([String(rows.length+1),h.name,corp?"Corporate":"Individual","—",
               h.address||"","",h.idno||"","—",p.date,"—"]);""",
"""    rows.push([String(rows.length+1),h.name,corp?"Corporate":"Individual","—",
               h.address||"","",h.idno||"","—",p.date,"—","",""]);""")
rep("""  const ctrls=(bookRows("controllers")||[]).map(r=>({
    name:r[1],type:r[2],aliases:r[3],address:r[4],nationality:r[5],
    id_no:r[6],dob:r[7],date_became:r[8],date_ceased:r[9]}));""",
"""  const ctrls=(bookRows("controllers")||[]).map(r=>({
    name:r[1],type:r[2],aliases:r[3],address:r[4],nationality:r[5],
    id_no:r[6],dob:r[7],date_became:r[8],date_ceased:r[9],email:r[10]||"",contact:r[11]||""}));
  const rds=(bookRows("rds")||[]).map(r=>({name:r[1],position:r[2],cls:r[3],shares:r[4],nature:r[5],
    date:r[6],how:r[7],notice:r[8],entered:r[9]}));""")
rep("""  return {company:company,controllers:ctrls,
          nominee_director:nds[0]||{},nominee_shareholder:nss[0]||{},""",
"""  return {company:company,controllers:ctrls,rds:rds,
          nominee_director:nds[0]||{},nominee_shareholder:nss[0]||{},""")
rep("""    return [i+1,x.name||"",corp?"Corporate":"Individual",x.aliases||"—",x.address||"",x.nationality||"—",x.id_no||"",corp?"—":(dfmt(x.dob)||"—"),x.date_became||c.reg_date_fmt||"—",x.date_ceased||"—"];
  });
  if(!rows.length)rows.push([1,"—","—","—","—","—","—","—","—","—"]);
  const H=["No.","Full name","Type","Aliases","Residential / Registered office address","Nationality / Jurisdiction","ID / UEN no.","Date of birth","Date became controller","Date ceased"];
  const W=[520,2200,1300,1500,3100,1700,1700,1300,1700,1200];""",
"""    return [i+1,x.name||"",corp?"Corporate":"Individual",x.aliases||"—",x.address||"",x.nationality||"—",x.id_no||"",corp?"—":(dfmt(x.dob)||"—"),x.date_became||c.reg_date_fmt||"—",x.date_ceased||"—",x.email||"",x.contact||""];
  });
  if(!rows.length)rows.push([1,"—","—","—","—","—","—","—","—","—","—","—"]);
  const H=["No.","Full name","Type","Aliases","Residential / Registered office address","Nationality / Jurisdiction","ID / UEN no.","Date of birth","Date became controller","Date ceased","Email address","Contact number"];
  const W=[400,1900,1100,1100,2600,1400,1500,1100,1300,1000,1900,1300];""")

# ── 6. s164 register: seed, sheet, print ──────────────────────────────────────
rep("""function buildRORC(d,ref){""",
"""/* s164 register seed: one row per director / CEO per class held at incorporation */
function rdsSeed(d,inc){
  const same=(a,b)=>{const n=x=>String(x||"").toUpperCase().replace(/[^A-Z0-9\\u4e00-\\u9fff]/g,"");return n(a)&&n(a)===n(b);};
  const people=(d.directors||[]).filter(x=>x&&x.name).map(x=>({name:x.name,id:x.id_no,pos:"Director"}))
    .concat((d.officers||[]).filter(o=>o&&o.name&&/chief executive/i.test(o.position||"")&&!(d.directors||[]).some(x=>same(x.name,o.name))).map(o=>({name:o.name,id:o.id_no,pos:"Chief Executive Officer"})));
  const ns=d.nominee_shareholder||{};
  const out=[];
  people.forEach(p=>{
    (d.shareholders||[]).filter(sh=>!String(sh.holder_type||"").toLowerCase().startsWith("corp")&&(same(sh.name,p.name)||(p.id&&sh.id_no&&same(sh.id_no,p.id)))).forEach(sh=>{
      out.push([out.length+1,p.name,p.pos,String(sh.class||"ORDINARY").toUpperCase(),nfmt(sh.shares),
        (ns.name&&same(ns.name,p.name))?`Registered holder, as nominee for ${ns.nominator||"the nominator"}`:"Registered holder and beneficial owner",
        inc||"","Subscriber shares taken on incorporation",inc||"",inc||""]);
    });
  });
  return out;
}
function buildRDS(d,ref){
  const c=d.company;
  const rows=(d.rds||[]).map((x,i)=>[i+1,x.name||"",x.position||"",x.cls||"",x.shares||"",x.nature||"",x.date||"",x.how||"",x.notice||"",x.entered||""]);
  if(!rows.length)rows.push([1,"—","—","—","—","—","—","—","—","—"]);
  const H=["No.","Director / CEO","Position","Class of shares","Shares held","Nature of interest","Date acquired / changed","How it arose","Notice received (s165)","Entered on"];
  const W=[400,2000,1300,1300,1100,2600,1400,2600,1300,1300];
  const body=regHeader("REGISTER OF DIRECTORS' SHAREHOLDINGS",c.name,c.uen,ref)+table(H,rows,W)
    +para("",{after:80})+regFooter(ref,"RDS","Kept under section 164 of the Companies Act 1967 for each director and chief executive officer. Particulars are entered within 3 days of the notice given by the director or chief executive officer under section 165, and the register is open to inspection by members.");
  return buildDocx(body,true);
}
function buildRORC(d,ref){""")
rep("""    bookSheet(BOOK.ns,nsRows),
    bookSheet(BOOK.history,hist)
  ]));""",
"""    bookSheet(BOOK.ns,nsRows),
    bookSheet(BOOK.rds,rdsRows),
    bookSheet(BOOK.history,hist)
  ]));""")
rep("""  buildRORC,buildROND,buildRONS
};
window.generatePack=generatePack;""",
"""  buildRORC,buildROND,buildRONS,buildRDS,rdsSeed,para,table,buildDocx,regHeader,regFooter
};
window.generatePack=generatePack;""")
rep("""       buildRORC,buildROND,buildRONS}=window.AWDOC;""",
"""       buildRORC,buildROND,buildRONS,buildRDS,rdsSeed,para,table,buildDocx,regHeader,regFooter}=window.AWDOC;""")
rep("""  const book={company:await auxOf("COMPANY"),controllers:await auxOf("CONTROLLERS"),
              nd:await auxOf("NOMINEE DIRECTORS"),ns:await auxOf("NOMINEE SHAREHOLDERS"),
              history:await auxOf("HISTORY")};""",
"""  const book={company:await auxOf("COMPANY"),controllers:await auxOf("CONTROLLERS"),
              nd:await auxOf("NOMINEE DIRECTORS"),ns:await auxOf("NOMINEE SHAREHOLDERS"),
              rds:await auxOf("DIRECTORS SHAREHOLDINGS"),
              history:await auxOf("HISTORY")};""")
rep("""  for(const key of ["controllers","nd","ns","history"]){
    const sh=b[key];
    if(!sh||!sh.dirty)continue;""",
"""  for(const key of ["controllers","nd","ns","rds","history"]){
    const sh=b[key];
    if(!sh||!sh.dirty)continue;""")
rep("""  ["controllers","nd","ns","history"].forEach(k=>{
    if(b[k]&&b[k].rows)o[k]={rows:b[k].rows.map(r=>r.slice()),dirty:!!b[k].dirty};""",
"""  ["controllers","nd","ns","rds","history"].forEach(k=>{
    if(b[k]&&b[k].rows)o[k]={rows:b[k].rows.map(r=>r.slice()),dirty:!!b[k].dirty};""")
rep("""    ns:{rows:rows("ns"),headers:BOOK.ns.headers},
    history:{rows:[[ "1",inc||"","Incorporation",""",
"""    ns:{rows:rows("ns"),headers:BOOK.ns.headers},
    rds:{rows:rdsSeed(d,inc).map(r=>r.map(String)),headers:BOOK.rds.headers},
    history:{rows:[[ "1",inc||"","Incorporation",""")
rep("""  for(const [key,spec] of [["controllers",BOOK.controllers],["nd",BOOK.nd],
                           ["ns",BOOK.ns],["history",BOOK.history]]){""",
"""  for(const [key,spec] of [["controllers",BOOK.controllers],["nd",BOOK.nd],
                           ["ns",BOOK.ns],["rds",BOOK.rds],["history",BOOK.history]]){""")
rep("""  {key:"rons",sheet:"ns",file:"10 - Register of Nominee Shareholders",
   label:"Register of Nominee Shareholders",build:d=>buildRONS(d,"")}
];""",
"""  {key:"rons",sheet:"ns",file:"10 - Register of Nominee Shareholders",
   label:"Register of Nominee Shareholders",build:d=>buildRONS(d,"")},
  {key:"rds",sheet:"rds",file:"12 - Register of Directors' Shareholdings",
   label:"Register of Directors' Shareholdings (s164)",build:d=>buildRDS(d,"")}
];""")
# a case that changes a director's holding writes the register up as well as producing the notice
rep("""    files.push({name:`Notice of Director's Interest in Shares (s165) - ${sani(dir.name)} (${safe}).docx`,
      blob:new Blob([await mergeCurly(T.change,vals,{holdings,transactions})],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
  }
  return {files,skipped:""};""",
"""    files.push({name:`Notice of Director's Interest in Shares (s165) - ${sani(dir.name)} (${safe}).docx`,
      blob:new Blob([await mergeCurly(T.change,vals,{holdings,transactions})],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
    /* and the s164 register gains a line per class that moved */
    if(S.book&&S.book.rds){
      const rr=S.book.rds.rows;
      holdings.forEach(h=>rr.push([String(rr.length+1),dir.name,"Director",h.class_of_shares,h.shares_after,h.Nature_of_Interest,when,
        (mine.length?mine:S.moves).map(m=>m.label).join("; "),fmtIso(today()),fmtIso(today())]));
      S.book.rds.dirty=true;
    }
  }
  return {files,skipped:""};""")

# ── 14. CEO in the incorporation s165 notices ────────────────────────────────
rep("""  for(const dir of (d.directors||[])){
    if(!dir.name)continue;
    const mine=(d.shareholders||[]).filter(s=>!String(s.holder_type||"").toLowerCase().startsWith("corp")&&(sameHolder(s.name,dir.name)||(dir.id_no&&s.id_no&&sameHolder(s.id_no,dir.id_no))));""",
"""  const people=(d.directors||[]).filter(x=>x&&x.name)
    .concat((d.officers||[]).filter(o=>o&&o.name&&/chief executive/i.test(o.position||"")&&!(d.directors||[]).some(x=>sameHolder(x.name,o.name))));
  for(const dir of people){
    if(!dir.name)continue;
    const mine=(d.shareholders||[]).filter(s=>!String(s.holder_type||"").toLowerCase().startsWith("corp")&&(sameHolder(s.name,dir.name)||(dir.id_no&&s.id_no&&sameHolder(s.id_no,dir.id_no))));""")

# ── 5. ROND / RONS notices + set-up run output ───────────────────────────────
rep("""/* after a case — one s165(1)(b) notice per director whose holding the session's cases changed */""",
"""/* 13 / 14 — the nominee's own notice to the company (s386AL for a nominee director,
   s386ALB for a nominee shareholder), given on the date of incorporation where the
   person is a nominee then. Built in the house style from the same particulars the
   registers print. */
async function nomineeNotices(d){
  const c=d.company||{}, inc=c.reg_date_fmt||dfmt(c.reg_date)||"";
  const nds=(d.nominee_directors&&d.nominee_directors.length)?d.nominee_directors:((d.nominee_director&&(d.nominee_director.name||d.nominee_director.required))?[d.nominee_director]:[]);
  const nss=(d.nominee_shareholders&&d.nominee_shareholders.length)?d.nominee_shareholders:((d.nominee_shareholder&&d.nominee_shareholder.name)?[d.nominee_shareholder]:[]);
  const head=(title,section)=>para("ASSEMBLY WORKS",{bold:true,size:11,color:NAVY_||"1F3355",after:20})
    +para(`Date: ${inc||"____________"}`,{after:120})
    +para("To: The Board of Directors",{after:0})+para(c.name||"",{after:0})+para(c.registered_office||"",{after:200})
    +para(title,{bold:true,size:12,align:"center",after:40})+para(section,{italic:true,align:"center",after:200});
  const kv=rows=>table(["Particular","Details"],rows,[3200,6400]);
  const sign=who=>para("",{after:200})+para("Given by:",{after:200})+para("____________________________________",{after:0})+para(who,{after:0})+para(`Date: ____________________`,{after:0});
  const out=[];
  for(const nd of nds){ if(!nd.name)continue;
    const body=head("NOTICE BY A NOMINEE DIRECTOR","Section 386AL of the Companies Act 1967")
      +para(`I, ${nd.name}${nd.id_no?" ("+nd.id_no+")":""}, a director of the Company, give notice to the Company under section 386AL of the Companies Act 1967 that I am a nominee director of the Company, being a director who is accustomed or under an obligation, whether formal or informal, to act in accordance with the directions, instructions or wishes of the person named below, and I provide the following particulars for entry in the Company's register of nominee directors.`,{after:160})
      +kv([["Nominee director",nd.name],["ID / passport no.",nd.id_no||""],["Address",nd.address||""],["Date became a nominee director",nd.date_became||inc||""],
           ["Nominator — name",nd.nominator||""],["Nominator — ID / UEN",nd.nominator_id||""],["Nominator — nationality / jurisdiction",nd.nominator_nationality||""],["Nominator — address",nd.nominator_address||""]])
      +para("",{after:120})+para("I undertake to inform the Company within the statutory period of any change in these particulars, and of the date on which I cease to be a nominee director.",{after:120})
      +sign(nd.name);
    out.push({name:"13 - Nominee Director's Notice (s386AL)",bytes:await buildDocx(body,false)});
  }
  for(const ns of nss){ if(!ns.name)continue;
    const body=head("NOTICE BY A NOMINEE SHAREHOLDER","Section 386ALB of the Companies Act 1967")
      +para(`I, ${ns.name}${ns.id_no?" ("+ns.id_no+")":""}, a member of the Company, give notice to the Company under section 386ALB of the Companies Act 1967 that I hold the shares stated below as a nominee shareholder, being a member who is accustomed or under an obligation to exercise the voting rights, or to receive dividends, in accordance with the directions or on behalf of the person named below, and I provide the following particulars for entry in the Company's register of nominee shareholders.`,{after:160})
      +kv([["Nominee shareholder",ns.name],["ID / UEN no.",ns.id_no||""],["Shares held as nominee",`${ns.shares||""} ${ns.class||"ORDINARY"}`.trim()],["Date became a nominee shareholder",ns.date_became||inc||""],
           ["Nominator — name",ns.nominator||""],["Nominator — address",ns.nominator_address||""]])
      +para("",{after:120})+para("I undertake to inform the Company within the statutory period of any change in these particulars, and of the date on which I cease to be a nominee shareholder.",{after:120})
      +sign(ns.name);
    out.push({name:"14 - Nominee Shareholder's Notice (s386ALB)",bytes:await buildDocx(body,false)});
  }
  return out;
}
const NAVY_="1F3355";
/* after a case — one s165(1)(b) notice per director whose holding the session's cases changed */""")
rep("""    /* 11 — section 165 notices for the directors who take shares at incorporation */
    if(S.fresh&&S.incData){
      const dn=await directorNoticesAtIncorporation(S.incData);
      if(dn)files.push({name:`11 - Notice of Director's Interest in Shares (s165) (${safe}).docx`,
        blob:new Blob([dn.bytes],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
    }""",
"""    /* 11 — section 165 notices for the directors who take shares at incorporation;
       13 / 14 — the nominee director's and nominee shareholder's own notices */
    if(S.fresh&&S.incData){
      const dn=await directorNoticesAtIncorporation(S.incData);
      if(dn)files.push({name:`11 - Notice of Director's Interest in Shares (s165) (${safe}).docx`,
        blob:new Blob([dn.bytes],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
      for(const n of await nomineeNotices(S.incData))
        files.push({name:`${n.name} (${safe}).docx`,blob:new Blob([n.bytes],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
    }""")
rep("""    say(`<b>${esc2(name)} — UEN ${esc2(uen)}.</b> The resolutions (05), the register book, the registers, all `+
        `${S.rows.length} first certificates and the section 165 notice for each director who takes shares (11) are ready — one run writes them together. The First Directors' Resolution `+
        `is dated ${esc2(fmtIso(inc))}; the Director's and Member's Resolutions carry a date line to complete by hand. `+
        `Nothing is written until you generate.`,"ok");""",
"""    say(`<b>${esc2(name)} — UEN ${esc2(uen)}.</b> The First Directors' Resolution (05), the register book, the registers `+
        `(including the s164 register of directors' shareholdings), all ${S.rows.length} first certificates, the section 165 notice for each `+
        `director who takes shares (11) and any nominee's own notice (13 / 14) are ready — one run writes them together. `+
        `The subscriber shares are a deemed allotment under s63(3), so no allotment resolution is produced for them. `+
        `Nothing is written until you generate.`,"ok");""")

# ── 13. 00A BizFile Keying Sheet with the Part 1 pack ────────────────────────
rep("""    add(`00 - Confirmation of Particulars (${safe}).docx`,await buildConfirmation(d,ref));
    manifest.push({name:`00 - Confirmation of Particulars (${safe}).docx`,note:"client to check and sign before lodgement"});""",
"""    add(`00 - Confirmation of Particulars (${safe}).docx`,await buildConfirmation(d,ref));
    manifest.push({name:`00 - Confirmation of Particulars (${safe}).docx`,note:"client to check and sign before lodgement"});
    add(`00A - BizFile Keying Sheet (${safe}).docx`,await buildKeyingSheet(d,ref));
    manifest.push({name:`00A - BizFile Keying Sheet (${safe}).docx`,note:"internal — every field as it is to be keyed, incl. paid-up, the secretary line and the RORC / ROND / RONS central lodgement"});""")
rep("""function buildRORC(d,ref){""",
"""/* 00A — the BizFile keying sheet. Internal, not for signature: every field in the
   order the screens ask for it, with the traps the reviews keep finding
   (paid-up left at 0.00, the secretary missing from Position Holders, controller
   particulars not lodged centrally at incorporation) spelt out beside the value. */
function buildKeyingSheet(d,ref){
  const c=d.company||{}, s=d.secretary||{}, nd=d.nominee_director||{}, ns=d.nominee_shareholder||{};
  const same=(a,b)=>{const n=x=>String(x||"").toUpperCase().replace(/[^A-Z0-9\\u4e00-\\u9fff]/g,"");return n(a)&&n(a)===n(b);};
  const kv=rows=>table(["BizFile field","Key exactly this","Check"],rows,[2800,4800,2000]);
  const dirs=(d.directors||[]).filter(x=>x.name).slice();
  if(nd.required&&nd.name&&!dirs.some(x=>same(x.name,nd.name)))dirs.push({name:nd.name,id_no:nd.id_no,nationality:nd.nationality,address:nd.address,nominee:true});
  const cur=(c.paid_up_currency||"SGD").toUpperCase();
  let body=para("ASSEMBLY WORKS",{bold:true,size:11,color:NAVY,after:20})
    +para("BIZFILE KEYING SHEET — INCORPORATION OF A PRIVATE COMPANY LIMITED BY SHARES",{bold:true,size:13,color:NAVY,after:40})
    +para(`${c.name||""}    |    Pack ${ref||""}    |    Internal working document — not for signature, not for the client`,{size:9,color:"555555",after:160})
    +para("Key each screen from this sheet, in this order, and tick the Check column as you go. The values are the ones the client confirmed on document 00; if anything differs from the signed 00, stop and re-confirm — do not key a value that is not on the signed form.",{italic:true,size:9,color:GREY,after:160});
  body+=para("1. Company",{bold:true,size:11,color:NAVY,after:60})
    +kv([["Proposed / approved name",c.name||"","matches the name application exactly"],
         ["Company type","Private company limited by shares (Pte. Ltd.)",""],
         ["Primary SSIC",`${c.ssic_primary||""} — ${c.ssic_primary_desc||""}`,""],
         ["Secondary SSIC",c.ssic_secondary?`${c.ssic_secondary} — ${c.ssic_secondary_desc||""}`:"none",""],
         ["Registered office",c.registered_office||"","unit number as written (#23-09, not #23-9)"],
         ["Office hours","as per AW standard",""],
         ["Constitution",c.constitution==="custom"?"Own constitution — upload":"Model Constitution",""],
         ["Financial year end",c.fye_first||"","first FYE as confirmed on 00"],
         ["Company email / phone",`${c.email||""} / ${c.phone||""}`,""]]);
  body+=para("",{after:60})+para("2. Share capital — two separate inputs",{bold:true,size:11,color:NAVY,after:60})
    +kv([["Currency",cur,""],["Number of shares",nfmt(c.total_shares||""),""],["Class",(d.shareholders[0]&&d.shareholders[0].class)||"ORDINARY",""],
         ["ISSUED share capital",`${cur} ${c.paid_up_amount||""}`,""],
         ["PAID-UP share capital",`${cur} ${c.paid_up_amount||""}`,"NOT 0.00 — the screen defaults to zero"],
         ["Shares payable","All in cash",""]]);
  body+=para("",{after:60})+para("3. Position holders — every director AND the secretary",{bold:true,size:11,color:NAVY,after:60});
  dirs.forEach((x,i)=>{ body+=kv([[`Director ${i+1}${x.nominee?" (AW nominee)":""}`,x.name||"",""],["ID type / number",`${x.id_type||""} ${x.id_no||""}`,"NRIC for a Singaporean, FIN for a pass holder — never the passport"],
      ["Nationality",x.nationality||"","a nationality, not 'PR'"],["Date of birth",dfmt(x.dob)||"",""],["Residential address",x.address||"",""],["Email / phone",`${x.email||""} / ${x.contact||""}`,""],["Date of appointment","date of incorporation",""],["Nominee director?",x.nominee||same(x.name,nd.name)?"YES — key the nominator below":"No",""]])+para("",{after:40}); });
  body+=kv([["SECRETARY",s.name||"","must appear in Position Holders — the form submits without one"],["ID",`${s.id_type||""} ${s.id_no||""}`,""],["Address",s.address||"",""],["Date of appointment","date of incorporation",""]]);
  (d.officers||[]).filter(o=>o.name).forEach(o=>{ body+=para("",{after:40})+kv([[o.position||"Officer",o.name||"",""],["ID",`${o.id_type||""} ${o.id_no||""}`,""]]); });
  body+=para("",{after:60})+para("4. Shareholders / subscriber share allotment block",{bold:true,size:11,color:NAVY,after:60});
  (d.shareholders||[]).forEach((x,i)=>{ const corp=String(x.holder_type||"").toLowerCase().startsWith("corp");
    body+=kv([[`Shareholder ${i+1} (${corp?"corporate":"individual"})`,x.name||"",""],["ID / UEN",`${x.id_type||""} ${x.id_no||""}`,""],["Nationality / place of incorporation",x.nationality||"",""],["Address",x.address||"",""],
      ["Shares / class",`${nfmt(x.shares)} ${x.class||"ORDINARY"}`,""],["Amount paid",`${(x.currency||cur).toUpperCase()} ${x.amount||""}`,"issued = paid-up for this holding"],["Email / phone",`${x.email||""} / ${x.contact||""}`,""]])+para("",{after:40}); });
  body+=para("",{after:60})+para("5. Registrable controllers — lodged to ACRA's central register AT incorporation",{bold:true,size:11,color:NAVY,after:60})
    +para("Companies incorporated on or after 16 June 2025 lodge the RORC, ROND and RONS particulars at the time of incorporation, not afterwards. Email address and contact number are prescribed particulars.",{italic:true,size:9,color:GREY,after:80});
  const ctrls=(d.controllers||[]).filter(x=>x.name);
  if(!ctrls.length)body+=para("No shareholder reaches 25% — declare that the company has no registrable controller by shareholding, and check whether anyone controls it by other means before keying 'none'.",{after:80});
  ctrls.forEach((x,i)=>{ const corp=String(x.type||"").toLowerCase().startsWith("corp");
    body+=kv([[`Controller ${i+1} (${corp?"corporate":"individual"})`,x.name||"",""],["ID / UEN",`${x.id_type||""} ${x.id_no||""}`,""],["Nationality / jurisdiction",x.nationality||"",""],[corp?"Registered office":"Residential address",x.address||"",""],
      corp?["Legal form / register",`${x.legal_form||""} / ${x.register_name||""}`,""]:["Date of birth",dfmt(x.dob)||"",""],["EMAIL",x.email||"","prescribed since 16 Jun 2025"],["CONTACT NUMBER",x.contact||"","prescribed since 16 Jun 2025"],["Date became controller","date of incorporation",""],["Nature of control","holds 25% or more of the shares",""]])+para("",{after:40}); });
  body+=para("",{after:60})+para("6. Nominee director / nominee shareholder — central ROND / RONS at incorporation",{bold:true,size:11,color:NAVY,after:60});
  if(nd.required&&nd.name)body+=kv([["Nominee director",nd.name,""],["Nominator — name",nd.nominator||"",""],["Nominator — ID / UEN",nd.nominator_id||"",""],["Nominator — nationality",nd.nominator_nationality||"",""],["Nominator — address",nd.nominator_address||"",""],["Date became nominee","date of incorporation",""]]);
  else body+=para("Declare: no nominee director — but only if no director is accustomed or obliged to act on a shareholder's directions (s386AL(8)), including a client-supplied resident director.",{after:80});
  if(ns.name)body+=para("",{after:40})+kv([["Nominee shareholder",ns.name,""],["Shares held as nominee",`${ns.shares||""} ${ns.class||"ORDINARY"}`,""],["Nominator — name",ns.nominator||"",""],["Nominator — address",ns.nominator_address||"",""],["Date became nominee","date of incorporation",""]]);
  else body+=para("Declare: no nominee shareholder — no member holds on trust or votes on another's directions.",{after:80});
  body+=para("",{after:60})+para("7. CSP declaration",{bold:true,size:11,color:NAVY,after:60})
    +kv([["Identity verified for every officer and member","CIF signed, ID checked, screening closed","do not lodge while Artemis is still at name-scan"],
         ["Consents on file (s173C)",`Form 45 × ${dirs.length}, Form 45B × 1`,"signed copies at the registered office"],
         ["Signed 00 Confirmation of Particulars","on file","the values above must match it"]]);
  return buildDocx(body,false);
}
function buildRORC(d,ref){""")

# ── 12. KYC tick in the process strip; manual steps without a gate ───────────
rep("""  {k:"crmok", t:"CRM record approved", d:r=>!!(r.crm&&r.crm.status==="approved"),     hint:"Section 10 — approved by name"},""",
"""  {k:"kyc",   t:"KYC evidence & screening approved", d:r=>!!(r.kyc_ok),              hint:"ID verification stills, proof of address, Artemis screening result and risk rating approved — ticked by name", manual:true},
  {k:"crmok", t:"CRM record approved", d:r=>!!(r.crm&&r.crm.status==="approved"),     hint:"Section 10 — approved by name"},""")
rep("""  box.innerHTML=`<span class="pname">${hx(r.name||"Untitled")}</span>`+STEPS.map((s,i)=>{ const done=!!s.d(r); const can=s.manual&&!done&&STEPS.find(x=>x.k===s.after).d(r);""",
"""  box.innerHTML=`<span class="pname">${hx(r.name||"Untitled")}</span>`+STEPS.map((s,i)=>{ const done=!!s.d(r); const can=s.manual&&!done&&(!s.after||STEPS.find(x=>x.k===s.after).d(r));""")
rep("""  if(k==="signed"){""",
"""  if(k==="kyc"){ const by=prompt("KYC evidence on file and Artemis screening / risk rating approved — confirmed by whom?"); if(!by)return; AW_REGISTER.meta({kyc_ok:{by,at:new Date().toISOString()}}); renderProgress(); return; }
  if(k==="signed"){""")

# ── wording ──────────────────────────────────────────────────────────────────
rep("""Reference no. assigned automatically · confirmation and consents, documents 00–04 and 06 (the resolutions follow incorporation)</span>""",
"""Reference no. assigned automatically · confirmation, keying sheet and consents — 00, 00A, 01–04 and 06 (the resolution follows incorporation)</span>""")
rep("""      <span>Resolutions, register book, registers, share certificates</span></button>""",
"""      <span>First Directors' Resolution, register book, registers, certificates, s165 and nominee notices</span></button>""")

open(DST, "w", encoding="utf-8").write(s)
print("patched", len(s))
