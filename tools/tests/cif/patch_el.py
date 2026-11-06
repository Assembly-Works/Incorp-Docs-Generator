#!/usr/bin/env python3
"""Patch (6 Nov 2026): Engagement Letter cl 3 — no "Schedule A" (it never existed); fees refer to the
accepted quotation and the invoice. Also: Register of Members and Register of Directors & Secretaries
printed from the book (15 / 16) so the pack matches the invoice wording. Runs on the output of patch_audit.py."""
import sys, base64
SRC, DST = sys.argv[1], sys.argv[2]
s = open(SRC, encoding="utf-8").read()
def rep(old, new, n=1):
    global s
    c = s.count(old)
    if c != n: raise SystemExit(f"expected {n} match, found {c}: {old[:90]!r}")
    s = s.replace(old, new)
a0 = s.index('"A - Engagement Letter.docx": "'); v0 = a0 + len('"A - Engagement Letter.docx": "'); v1 = s.index('"', v0)
s = s[:v0] + base64.b64encode(open("tpl/A2 - Engagement Letter.docx", "rb").read()).decode() + s[v1:]

# Register of Members / Register of Directors & Secretaries — straight prints of what the book and the
# intake hold. For a private company the operative registers are ACRA's electronic ones (s196A, s173);
# these are the company's own working copies, which the engagement letter and invoice promise.
rep("""function buildRDS(d,ref){""",
"""function buildROM(d,ref){
  const c=d.company; const inc=c.reg_date_fmt||dfmt(c.reg_date)||"";
  const rows=(d.members||[]).map((m,i)=>[i+1,m.name||"",m.id_no||"",m.address||"",m.cls||"ORDINARY",m.shares||"",m.paid||"",m.cert||"",m.entered||inc,m.ceased||"—"]);
  if(!rows.length)rows.push([1,"—","—","—","—","—","—","—","—","—"]);
  const H=["No.","Member","ID / UEN no.","Address","Class","Shares held","Amount paid","Certificate no(s).","Date entered","Date ceased"];
  const W=[400,2200,1400,3000,1100,1100,1200,1300,1300,1100];
  const body=regHeader("REGISTER OF MEMBERS",c.name,c.uen,ref)+table(H,rows,W)
    +para("",{after:80})+regFooter(ref,"ROM","For a private company the register of members is the electronic register kept by the Registrar under section 196A of the Companies Act 1967; this is the company's own working copy, kept in step with the register of share certificates.");
  return buildDocx(body,true);
}
function buildRODS(d,ref){
  const c=d.company; const inc=c.reg_date_fmt||dfmt(c.reg_date)||"";
  const rows=(d.officers_all||[]).map((o,i)=>[i+1,o.name||"",o.position||"",o.id_no||"",o.nationality||"",o.address||"",o.appointed||inc,o.ceased||"—"]);
  if(!rows.length)rows.push([1,"—","—","—","—","—","—","—"]);
  const H=["No.","Name","Office","ID / passport no.","Nationality","Address","Date of appointment","Date ceased"];
  const W=[400,2600,1800,1600,1500,3400,1500,1200];
  const body=regHeader("REGISTER OF DIRECTORS, CHIEF EXECUTIVE OFFICERS AND SECRETARIES",c.name,c.uen,ref)+table(H,rows,W)
    +para("",{after:80})+regFooter(ref,"RODS","The Registrar keeps the register of a company's directors, chief executive officers, secretaries and auditors under section 173 of the Companies Act 1967; this is the company's own working copy of the particulars lodged.");
  return buildDocx(body,true);
}
function buildRDS(d,ref){""")
rep("""  buildRORC,buildROND,buildRONS,buildRDS,rdsSeed,para,table,buildDocx,regHeader,regFooter
};""",
"""  buildRORC,buildROND,buildRONS,buildRDS,rdsSeed,buildROM,buildRODS,para,table,buildDocx,regHeader,regFooter
};""")
rep("""       buildRORC,buildROND,buildRONS,buildRDS,rdsSeed,para,table,buildDocx,regHeader,regFooter}=window.AWDOC;""",
"""       buildRORC,buildROND,buildRONS,buildRDS,rdsSeed,buildROM,buildRODS,para,table,buildDocx,regHeader,regFooter}=window.AWDOC;""")
# the set-up run prints both from the intake + the certificate rows; a later run prints the members from the live rows
rep("""      for(const n of await nomineeNotices(S.incData))
        files.push({name:`${n.name} (${safe}).docx`,blob:new Blob([n.bytes],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
    }""",
"""      for(const n of await nomineeNotices(S.incData))
        files.push({name:`${n.name} (${safe}).docx`,blob:new Blob([n.bytes],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"})});
      const dd=S.incData, incF=dd.company.reg_date_fmt||"";
      const members=membersFromRows();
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
    }""")
rep("""/* after a case — one s165(1)(b) notice per director whose holding the session's cases changed */""",
"""/* the register of members as the live certificate rows show it: one line per holder per class */
function membersFromRows(){
  const by={};
  (S.rows||[]).forEach(r=>{ if(!ACTIVE(r.vals.status))return; const k=String(r.vals.holder||"").toUpperCase()+"|"+String(r.vals.class||"ORDINARY").toUpperCase();
    if(!by[k])by[k]={name:r.vals.holder||"",id_no:r.vals.idno||"",address:r.vals.address||"",cls:String(r.vals.class||"ORDINARY").toUpperCase(),shares:0,certs:[],entered:fmtIso(r.vals.issued)||""};
    by[k].shares+=Number(r.vals.shares)||0; by[k].certs.push(String(r.vals.cert)); if(r.vals.issued&&(!by[k].entered||fmtIso(r.vals.issued)<by[k].entered))by[k].entered=fmtIso(r.vals.issued); });
  return Object.values(by).map(m=>({name:m.name,id_no:m.id_no,address:m.address,cls:m.cls,shares:nfmt(m.shares),paid:"",cert:m.certs.join(", "),entered:m.entered}));
}
/* after a case — one s165(1)(b) notice per director whose holding the session's cases changed */""")
open(DST, "w", encoding="utf-8").write(s)
print("patched", len(s))
