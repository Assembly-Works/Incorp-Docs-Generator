#!/usr/bin/env python3
"""Patch (5 Nov 2026): Joey's Director's Shareholding Notice (s165) template.
Part 2 set-up run -> one s165(1)(a) notice per director who takes shares at incorporation (11).
Part 2 case run    -> one s165(1)(b) notice per director whose holding the case changed.
Runs on the output of patch_stages.py."""
import sys, base64
SRC, DST = sys.argv[1], sys.argv[2]
s = open(SRC, encoding="utf-8").read()
def rep(old, new, n=1):
    global s
    c = s.count(old)
    if c != n: raise SystemExit(f"expected {n} match, found {c}: {old[:90]!r}")
    s = s.replace(old, new)
b64 = lambda p: base64.b64encode(open(p, "rb").read()).decode()
initial = b64("dsn/I - Director's Shareholding Notice (s165) - on becoming a director.docx")
change  = b64("dsn/I2 - Director's Shareholding Notice (s165) - change in interest.docx")

# 1. the two templates, beside the others
rep("<script>window.SC_TEMPLATE=",
    "<script>window.DSN_TEMPLATES={initial:\"" + initial + "\",change:\"" + change + "\"};</script>\n<script>window.SC_TEMPLATE=")

# 2. the COMPANY sheet records who the directors are, so a later case can tell a director from any other holder
rep("""    ["Company secretary",s.name],["Secretary ID type",s.id_type],["Secretary ID no.",s.id_no],""",
"""    ["Company secretary",s.name],["Secretary ID type",s.id_type],["Secretary ID no.",s.id_no],
    ["Directors",(d.directors||[]).filter(x=>x&&x.name).map(x=>x.name+(x.id_no?" ("+x.id_no+")":"")).join("; ")],""")

# 3. the merge + builders, inside the Part 2 IIFE
rep("""async function generate(){
  const btn=$("genBtn"); btn.disabled=true; const old=btn.innerHTML; btn.textContent="Working…";""",
r"""/* ───── Director's Shareholding Notice, section 165 (Joey's template, 5 Nov 2026) ─────
   The template uses {Field} markers and {#rows}…{/rows} table-row loops, so it is
   merged here rather than through the «guillemet» engine. Text is joined per
   paragraph before matching, so a marker split across runs still fills. */
async function mergeCurly(b64,vals,loops){
  const zip=await JSZip.loadAsync(Uint8Array.from(atob(b64),c=>c.charCodeAt(0)));
  const fill=(xml,ctx)=>{
    const doc=new DOMParser().parseFromString(xml,"application/xml");
    const texts=p=>Array.from(p.getElementsByTagNameNS(WNS,"t"));
    const setPara=(p,fn)=>{ const ts=texts(p); if(!ts.length)return; const joined=ts.map(t=>t.textContent).join(""); if(joined.indexOf("{")<0)return; const out=fn(joined); ts[0].textContent=out; ts[0].setAttributeNS(XMLNS,"xml:space","preserve"); ts.slice(1).forEach(t=>t.textContent=""); };
    const sub=(txt,o)=>txt.replace(/\{([A-Za-z_][A-Za-z0-9_]*)\}/g,(m,k)=>(o&&o[k]!=null)?String(o[k]):(ctx[k]!=null?String(ctx[k]):""));
    for(const name in (loops||{})){
      const rows=Array.from(doc.getElementsByTagNameNS(WNS,"tr")).filter(tr=>texts(tr).map(t=>t.textContent).join("").indexOf("{#"+name+"}")>=0);
      for(const tr of rows){
        const items=loops[name]||[]; const parent=tr.parentNode;
        items.forEach(item=>{ const c=tr.cloneNode(true);
          Array.from(c.getElementsByTagNameNS(WNS,"p")).forEach(p=>setPara(p,t=>sub(t.replace("{#"+name+"}","").replace("{/"+name+"}",""),item)));
          parent.insertBefore(c,tr); });
        if(!items.length){ const c=tr.cloneNode(true); Array.from(c.getElementsByTagNameNS(WNS,"p")).forEach(p=>setPara(p,t=>sub(t.replace("{#"+name+"}","").replace("{/"+name+"}",""),{}).replace(/^\s*:\s*$/,"")));  parent.insertBefore(c,tr); }
        parent.removeChild(tr);
      }
    }
    Array.from(doc.getElementsByTagNameNS(WNS,"p")).forEach(p=>setPara(p,t=>sub(t,null)));
    return new XMLSerializer().serializeToString(doc);
  };
  for(const name of ["word/document.xml","word/header1.xml","word/header2.xml","word/footer1.xml"]){
    const f=zip.file(name); if(!f)continue;
    zip.file(name,fill(await f.async("string"),vals));
  }
  return zip.generateAsync({type:"uint8array"});
}
const sameHolder=(a,b)=>{ const n=x=>String(x||"").toUpperCase().replace(/[^A-Z0-9一-鿿]/g,""); return n(a)&&n(a)===n(b); };
function holdingsOf(rows,name){ const h={}; rows.forEach(r=>{ if(!ACTIVE(r.vals.status)||!sameHolder(r.vals.holder,name))return; const c=String(r.vals.class||"ORDINARY").toUpperCase(); h[c]=(h[c]||0)+(Number(r.vals.shares)||0); }); return h; }
function natureOf(name,nss){ const n=(nss||[]).find(x=>sameHolder(x.name,name)&&!x.date_ceased); return n?`Registered holder, as nominee for ${n.nominator||"the nominator"}`:"Registered holder and beneficial owner"; }
/* 11 — one s165(1)(a) notice per director who takes shares on incorporation */
async function directorNoticesAtIncorporation(d){
  const T=window.DSN_TEMPLATES; if(!T||!T.initial)return null;
  const inc=d.company.reg_date_fmt||dfmt(d.company.reg_date)||"";
  const nss=d.nominee_shareholders||(d.nominee_shareholder&&d.nominee_shareholder.name?[d.nominee_shareholder]:[]);
  const parts=[], who=[];
  for(const dir of (d.directors||[])){
    if(!dir.name)continue;
    const mine=(d.shareholders||[]).filter(s=>!String(s.holder_type||"").toLowerCase().startsWith("corp")&&(sameHolder(s.name,dir.name)||(dir.id_no&&s.id_no&&sameHolder(s.id_no,dir.id_no))));
    if(!mine.length)continue;
    const holdings=mine.map(s=>({class_of_shares:String(s.class||"ORDINARY").toUpperCase(),Nature_of_Interest:natureOf(s.name,nss),shares_before:"Nil",movement_label:"Acquired",shares_moved:nfmt(s.shares),shares_after:nfmt(s.shares)}));
    const transactions=mine.map((s,i)=>({no:i+1,class_of_shares:String(s.class||"ORDINARY").toUpperCase(),how:"Subscriber shares taken on the incorporation of the Company",shares:nfmt(s.shares),consideration:(s.amount?`${(s.currency||d.company.paid_up_currency||"SGD").toUpperCase()} ${nfmt(s.amount)} paid up`:"As stated in the constitution / application for shares")}));
    const vals={Notice_Date:inc,Company_Name:d.company.name||"",Company_UEN:d.company.uen||"",Registered_Office_Address:d.company.registered_office||"",Director_Name:dir.name,Change_Date:inc};
    parts.push(await mergeCurly(T.initial,vals,{holdings,transactions})); who.push(dir.name);
  }
  if(!parts.length)return null;
  return {bytes:parts.length===1?parts[0]:await combineDocx(parts),who};
}
/* after a case — one s165(1)(b) notice per director whose holding the session's cases changed */
async function directorNoticesAfterCases(){
  const T=window.DSN_TEMPLATES; if(!T||!T.change||!S||!S.moves.length)return {files:[],skipped:""};
  const b=(S.book||{}); const kv={}; if(b.company)for(const r of b.company.rows)kv[normHead(r[0])]=String(r[1]==null?"":r[1]).trim();
  const list=(kv.directors||"").split(";").map(x=>x.trim()).filter(Boolean).map(x=>({name:x.replace(/\s*\([^)]*\)\s*$/,""),id:(x.match(/\(([^)]*)\)\s*$/)||[])[1]||""}));
  if(!list.length)return {files:[],skipped:"This register book does not list the directors (older book) — check by hand whether a director's interest changed (section 165 notice within 2 business days)."};
  const before=S.history.length?S.history[0].rows:S.rows;
  const d=dataFromBook(); const nss=d.nominee_shareholders||[];
  const safe=sani(S.company||"Company").toUpperCase();
  const when=(S.lastCase&&S.lastCase.date)||fmtIso(today());
  const files=[];
  for(const dir of list){
    const was=holdingsOf(before,dir.name), now=holdingsOf(S.rows,dir.name);
    const classes=[...new Set(Object.keys(was).concat(Object.keys(now)))].filter(c=>(was[c]||0)!==(now[c]||0));
    if(!classes.length)continue;
    const holdings=classes.map(c=>{ const diff=(now[c]||0)-(was[c]||0); return {class_of_shares:c,Nature_of_Interest:natureOf(dir.name,nss),shares_before:was[c]?nfmt(was[c]):"Nil",movement_label:diff>0?"Acquired":"Disposed of",shares_moved:nfmt(Math.abs(diff)),shares_after:now[c]?nfmt(now[c]):"Nil"}; });
    const mine=S.moves.filter(m=>new RegExp(dir.name.replace(/[.*+?^${}()|[\]\\]/g,"\\$&"),"i").test(m.label));
    const transactions=(mine.length?mine:S.moves).map((m,i)=>({no:i+1,class_of_shares:(m.label.match(/\b(ORDINARY|PREFERENCE|[A-Z ]+ SHARES?)\b/)||[,classes[0]])[1]||classes[0],how:m.label,shares:(m.label.match(/[\d,]+/)||[""])[0],consideration:"As per the instrument / resolution"}));
    const vals={Notice_Date:fmtIso(today()),Company_Name:S.company||"",Company_UEN:S.uen||"",Registered_Office_Address:d.company.registered_office||"",Director_Name:dir.name,Change_Date:when};
    files.push({name:`Notice of Director's Interest in Shares (s165) - ${sani(dir.name)} (${safe}).docx`,
      blob:new Blob([await mergeCurly(T.change,vals,{holdings,transactions})],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
  }
  return {files,skipped:""};
}

async function generate(){
  const btn=$("genBtn"); btn.disabled=true; const old=btn.innerHTML; btn.textContent="Working…";""")

# 4. set-up run: 11 beside 05 and the registers; case run: one notice per affected director
rep("""    /* the statutory registers, printed from the book's own sheets */
    if(S.regs&&S.regs.size){""",
"""    /* 11 — section 165 notices for the directors who take shares at incorporation */
    if(S.fresh&&S.incData){
      const dn=await directorNoticesAtIncorporation(S.incData);
      if(dn)files.push({name:`11 - Notice of Director's Interest in Shares (s165) (${safe}).docx`,
        blob:new Blob([dn.bytes],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
    }
    if(!S.fresh&&S.moves.length){
      const dn=await directorNoticesAfterCases();
      dn.files.forEach(f=>files.push(f));
      if(dn.skipped)window.__dsnNote=dn.skipped;
    }
    /* the statutory registers, printed from the book's own sheets */
    if(S.regs&&S.regs.size){""")
rep("""    say(`<b>${esc2(name)} — UEN ${esc2(uen)}.</b> The resolutions (05), the register book, the registers and all `+
        `${S.rows.length} first certificates are ready — one run writes them together. The First Directors' Resolution `+""",
"""    say(`<b>${esc2(name)} — UEN ${esc2(uen)}.</b> The resolutions (05), the register book, the registers, all `+
        `${S.rows.length} first certificates and the section 165 notice for each director who takes shares (11) are ready — one run writes them together. The First Directors' Resolution `+""")

open(DST, "w", encoding="utf-8").write(s)
print("patched", len(s))
