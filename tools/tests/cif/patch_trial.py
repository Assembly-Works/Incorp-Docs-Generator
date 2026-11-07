#!/usr/bin/env python3
"""Patch (7 Nov 2026): fixes from Joey's end-to-end trial (JADEROCK). Runs on the output of patch_pdf.py."""
import sys
SRC, DST = sys.argv[1], sys.argv[2]
s = open(SRC, encoding="utf-8").read()
def rep(old, new, n=1):
    global s
    c = s.count(old)
    if c != n: raise SystemExit(f"expected {n} match, found {c}: {old[:90]!r}")
    s = s.replace(old, new)

# 1. 05 — no underline for a secondary SSIC the company does not have
rep("""  const money=v=>{const n=parseFloat(String(v==null?"":v).replace(/[,\\s]/g,""));return isFinite(n)?n.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2}):String(v||"");};""",
"""  const money=v=>{const n=parseFloat(String(v==null?"":v).replace(/[,\\s]/g,""));return isFinite(n)?n.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2}):String(v||"");};
  if(!d.company.ssic_secondary){ base.SSIC_Secondary="None"; base.SSIC_Secondary_Desc="no secondary activity registered"; }""")

# 2. the pack reference reaches Part 2 through the sidebar too
rep("""  data:function(id){ const r=byId(id); if(!r||!r.data)return null; return Object.assign({},r.data,{pack_date:r.data.pack_date||r.pack_date||""}); },""",
"""  data:function(id){ const r=byId(id); if(!r||!r.data)return null; return Object.assign({},r.data,{pack_date:r.data.pack_date||r.pack_date||"",__ref:r.data.__ref||r.ref||""}); },""")

# 3. HISTORY line: one certificate is "certificate 001", not "001–001"
rep("""    `Company incorporated. Registers opened and certificates 001–${certNo((d.shareholders||[]).length)} issued.`,
    (d.shareholders||[]).length?`001–${certNo((d.shareholders||[]).length)}`:"","",""",
"""    `Company incorporated. Registers opened and certificate${(d.shareholders||[]).length===1?" 001":"s 001–"+certNo((d.shareholders||[]).length)} issued.`,
    (d.shareholders||[]).length?((d.shareholders||[]).length===1?"001":`001–${certNo((d.shareholders||[]).length)}`):"","",""")
rep("""    "All","Incorporation pack "+(ref||""),inc||""]];""",
"""    "All",ref?"Incorporation pack "+ref:"Incorporation pack",inc||""]];""")

# 4. RORC notice: a subscriber-controller became one on incorporation
rep("""        const became=d.company.reg_date_fmt||"";""",
"""        const became=d.company.reg_date_fmt||"On the incorporation of the Company";""")

# 5. Form 45: strike (ba) unless the person is the nominee; strike (bb) unless a FIN holder
rep("""          parts.form45.push(await mergeSection(b64,vals));
          if(dd.name)who.push(dd.name+(dd.nominee?" (nominee)":""));""",
"""          const f45=await mergeSection(b64,vals);
          parts.form45.push(await strikeForm45(f45,{nominee:!!dd.nominee,fin:/^[FGM]\\d{7}[A-Z]$/i.test(String(dd.id_no||"").trim())}));
          if(dd.name)who.push(dd.name+(dd.nominee?" (nominee)":""));""")
rep("""    for(const spec of PACK){
      if(spec.nomineeOnly&&!nomineeReq)continue;
      /* The three resolutions are passed by the company, so they are produced on""",
"""    /* Form 45 items (ba) (nominee by way of business) and (bb) (EP holder with MOM consent)
       are starred "delete where inapplicable": (ba) stays only for the nominee director,
       (bb) only for a FIN holder (the pass type is confirmed on the CIF). */
    const strikeForm45=async(bytes,o)=>{
      const zip=await JSZip.loadAsync(bytes);
      const xml=await zip.file("word/document.xml").async("string");
      const doc=new DOMParser().parseFromString(xml,"application/xml");
      const txt=p=>Array.from(p.getElementsByTagNameNS(WNS,"t")).map(t=>t.textContent).join("").trim();
      for(const p of Array.from(doc.getElementsByTagNameNS(WNS,"p"))){
        const t=txt(p); let strike=false;
        if(/^\\*\\(ba\\)/.test(t))strike=!o.nominee;
        else if(/^\\*\\(bb\\)/.test(t))strike=!o.fin;
        if(!strike)continue;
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

# 6. money everywhere: s165 notice consideration, keying sheet; "—" for an empty email / phone
rep("""how:"Subscriber shares taken on the incorporation of the Company",shares:nfmt(s.shares),consideration:(s.amount?`${(s.currency||d.company.paid_up_currency||"SGD").toUpperCase()} ${nfmt(s.amount)} paid up`:"As stated in the constitution / application for shares")}));""",
"""how:"Subscriber shares taken on the incorporation of the Company",shares:nfmt(s.shares),consideration:(s.amount?`${(s.currency||d.company.paid_up_currency||"SGD").toUpperCase()} ${money2(s.amount)} paid up`:"As stated in the constitution / application for shares")}));""")
rep("""const sameHolder=(a,b)=>{""",
"""const money2=v=>{const n=parseFloat(String(v==null?"":v).replace(/[,\\s]/g,""));return isFinite(n)?n.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2}):String(v||"");};
const sameHolder=(a,b)=>{""")
rep("""         ["Company email / phone",`${c.email||""} / ${c.phone||""}`,""]]);""",
"""         ["Company email / phone",(c.email||c.phone)?`${c.email||"—"} / ${c.phone||"—"}`:"— (none given — ask the client; ACRA asks for a contact)",""]]);""")
rep("""      ["Shares / class",`${nfmt(x.shares)} ${x.class||"ORDINARY"}`,""],["Amount paid",`${(x.currency||cur).toUpperCase()} ${x.amount||""}`,"issued = paid-up for this holding"],["Email / phone",`${x.email||""} / ${x.contact||""}`,""]])+para("",{after:40}); });""",
"""      ["Shares / class",`${nfmt(x.shares)} ${x.class||"ORDINARY"}`,""],["Amount paid",`${(x.currency||cur).toUpperCase()} ${moneyK(x.amount)}`,"issued = paid-up for this holding"],["Email / phone",`${x.email||"—"} / ${x.contact||"—"}`,""]])+para("",{after:40}); });""")
rep("""      ["Nationality",x.nationality||"","a nationality, not 'PR'"],["Date of birth",dfmt(x.dob)||"",""],["Residential address",x.address||"",""],["Email / phone",`${x.email||""} / ${x.contact||""}`,""],""",
"""      ["Nationality",x.nationality||"","a nationality, not 'PR'"],["Date of birth",dfmt(x.dob)||"",""],["Residential address",x.address||"",""],["Email / phone",`${x.email||"—"} / ${x.contact||"—"}`,""],""")
rep("""function buildKeyingSheet(d,ref){
  const c=d.company||{}, s=d.secretary||{}, nd=d.nominee_director||{}, ns=d.nominee_shareholder||{};""",
"""function buildKeyingSheet(d,ref){
  const c=d.company||{}, s=d.secretary||{}, nd=d.nominee_director||{}, ns=d.nominee_shareholder||{};
  const moneyK=v=>{const n=parseFloat(String(v==null?"":v).replace(/[,\\s]/g,""));return isFinite(n)?n.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2}):String(v||"");};""")
rep("""         ["ISSUED share capital",`${cur} ${c.paid_up_amount||""}`,""],
         ["PAID-UP share capital",`${cur} ${c.paid_up_amount||""}`,"NOT 0.00 — the screen defaults to zero"],""",
"""         ["ISSUED share capital",`${cur} ${moneyK(c.paid_up_amount)}`,""],
         ["PAID-UP share capital",`${cur} ${moneyK(c.paid_up_amount)}`,"NOT 0.00 — the screen defaults to zero"],""")

# 7. Register of Members: amount paid from the intake at set-up
rep("""function membersFromRows(){
  const by={};""",
"""function membersFromRows(intake){
  const paidOf=(name,cls)=>{ const sh=((intake&&intake.shareholders)||[]).find(x=>sameHolder(x.name,name)&&String(x.class||"ORDINARY").toUpperCase()===cls); return sh&&sh.amount?`${(sh.currency||(intake.company&&intake.company.paid_up_currency)||"SGD").toUpperCase()} ${money2(sh.amount)}`:""; };
  const by={};""")
rep("""  return Object.values(by).map(m=>({name:m.name,id_no:m.id_no,address:m.address,cls:m.cls,shares:nfmt(m.shares),paid:"",cert:m.certs.join(", "),entered:m.entered}));""",
"""  return Object.values(by).map(m=>({name:m.name,id_no:m.id_no,address:m.address,cls:m.cls,shares:nfmt(m.shares),paid:paidOf(m.name,m.cls),cert:m.certs.join(", "),entered:m.entered}));""")
rep("""      const members=membersFromRows();""","""      const members=membersFromRows(dd);""")

# 8. a practical warning on a tiny share count (s62A: one share cannot be partly transferred)
rep("""  const def=(el('cur').value||'SGD').trim().toUpperCase()||'SGD';
  const total=numOf(el('amt').value), sums=capitalByCurrency();""",
"""  if(sh.total!=null&&sh.total>0&&sh.total<10)
    out.notes.push(`Only ${fnum(sh.total)} share${sh.total===1?"":"s"} in issue: a holding this small cannot be partly transferred later without a subdivision (s71). 100 shares for the same paid-up capital costs nothing now — worth raising with the client before lodging.`);
  const def=(el('cur').value||'SGD').trim().toUpperCase()||'SGD';
  const total=numOf(el('amt').value), sums=capitalByCurrency();""")

open(DST, "w", encoding="utf-8").write(s)
print("patched", len(s))
