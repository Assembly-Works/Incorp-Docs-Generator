"""9 Nov 2026 — RORC / ROND / RONS sheets in the firm's 19-column Register Template shape
(+ email/contact; ROND/RONS carry the nominator's reg 10 particulars), intake fields for
them, Part 2 writers/readers through one column map, old-shape migration on load."""
import io, os, re
ROOT=os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)),"..","..",".."))
P=os.path.join(ROOT,"Incorporation Docs Generator.html")
s=io.open(P,encoding="utf-8").read()
def rep(a,b,n=1):
    global s
    c=s.count(a); assert c==n,(a[:80],c); s=s.replace(a,b)

# ───────────────────────── 1. intake HTML: nominee director + nominator particulars
rep('''      <div><label>Nominee director nationality</label><input id="nd_nat_own" value="SINGAPOREAN" oninput="up()"></div>
      <div></div>
      <div class="full"><label>Authorised person — which director signs?</label>''',
'''      <div><label>Nominee director nationality</label><input id="nd_nat_own" value="SINGAPOREAN" oninput="up()"></div>
      <div><label>Nominee director date of birth</label><input id="nd_dob" placeholder="12 March 1985" oninput="up()"></div>
      <div><label>Nominee director email</label><input id="nd_email" oninput="up()"></div>
      <div><label>Nominee director contact number</label><input id="nd_contact" oninput="up()"></div>
      <div class="full"><label>Authorised person — which director signs?</label>''')
rep('''      <div class="full"><label>Authorised person address</label><input id="nd_nomaddr" oninput="up()"></div>
    </div>
  </div>''',
'''      <div class="full"><label>Authorised person address</label><input id="nd_nomaddr" oninput="up()"></div>
      <div><label>Authorised person — individual or corporate?</label><select id="nd_nomtype" onchange="up()"><option>Individual</option><option>Corporate</option></select></div>
      <div><label>Authorised person date of birth</label><input id="nd_nomdob" placeholder="12 March 1985" oninput="up()"></div>
      <div><label>Authorised person email</label><input id="nd_nomemail" oninput="up()"></div>
      <div><label>Authorised person contact number</label><input id="nd_nomcontact" oninput="up()"></div>
      <div class="full sub">The authorised person is the nominator entered in the Register of Nominee Directors — the Act asks for their ID, date of birth, email and contact number as well as name, nationality and address.</div>
    </div>
  </div>''')
rep('''      <div><label>Nominator name</label><input id="ns_nom" oninput="up()"></div>
      <div class="full"><label>Nominator address</label><input id="ns_nomaddr" oninput="up()"></div>
    </div>''',
'''      <div class="full sub">Key the nominee shareholder's name exactly as the shareholder row in section 4 — the register takes the holder's own particulars from there.</div>
      <div><label>Nominator — individual or corporate?</label><select id="ns_nomtype" onchange="up()"><option>Individual</option><option>Corporate</option></select></div>
      <div><label>Nominator name</label><input id="ns_nom" oninput="up()"></div>
      <div><label>Nominator ID / passport / UEN no.</label><input id="ns_nomid" oninput="up()"></div>
      <div><label>Nominator nationality / jurisdiction</label><input id="ns_nomnat" oninput="up()"></div>
      <div><label>Nominator date of birth</label><input id="ns_nomdob" placeholder="12 March 1985" oninput="up()"></div>
      <div><label>Nominator email</label><input id="ns_nomemail" oninput="up()"></div>
      <div><label>Nominator contact number</label><input id="ns_nomcontact" oninput="up()"></div>
      <div class="full"><label>Nominator address</label><input id="ns_nomaddr" oninput="up()"></div>
    </div>''')
# authorised director pick also carries DOB / email / contact
rep('''  el('nd_nat').value=d.nationality;
  el('nd_nomaddr').value=d.address;
  up();''',
'''  el('nd_nat').value=d.nationality;
  el('nd_nomaddr').value=d.address;
  el('nd_nomdob').value=d.dob||''; el('nd_nomemail').value=d.email||''; el('nd_nomcontact').value=d.contact||'';
  el('nd_nomtype').value='Individual';
  up();''')
# intake data
rep('''      address:el('nd_addr').value.trim(),nominator:el('nd_nom').value.trim(),
      nominator_id:el('nd_nomid').value.trim(),
      nominator_nationality:el('nd_nat').value.trim(),nominator_address:el('nd_nomaddr').value.trim()
    }:{},''',
'''      address:el('nd_addr').value.trim(),nominator:el('nd_nom').value.trim(),
      dob:el('nd_dob').value.trim(),email:el('nd_email').value.trim(),contact:el('nd_contact').value.trim(),
      nominator_id:el('nd_nomid').value.trim(),
      nominator_nationality:el('nd_nat').value.trim(),nominator_address:el('nd_nomaddr').value.trim(),
      nominator_type:el('nd_nomtype').value,nominator_dob:el('nd_nomdob').value.trim(),
      nominator_email:el('nd_nomemail').value.trim(),nominator_contact:el('nd_nomcontact').value.trim()
    }:{},''')
rep('''      nominator:el('ns_nom').value.trim(),nominator_address:el('ns_nomaddr').value.trim()
    }:{}''',
'''      nominator:el('ns_nom').value.trim(),nominator_address:el('ns_nomaddr').value.trim(),
      nominator_type:el('ns_nomtype').value,nominator_id:el('ns_nomid').value.trim(),
      nominator_nationality:el('ns_nomnat').value.trim(),nominator_dob:el('ns_nomdob').value.trim(),
      nominator_email:el('ns_nomemail').value.trim(),nominator_contact:el('ns_nomcontact').value.trim(),
      /* the holder's own particulars come from the matching shareholder row */
      ...(function(){const n=el('ns_name').value.trim().toUpperCase();const m=shs.find(x=>String(x.name||'').trim().toUpperCase()===n);return m?{holder_type:m.holder_type,id_type:m.id_type,nationality:m.nationality,dob:m.dob,address:m.address,email:m.email,contact:m.contact,legal_form:m.legal_form,register_name:m.register_name}:{};})()
    }:{}''')

# ───────────────────────── 2. the sheet shapes
rep('''const BOOK={
  company:{sheet:"COMPANY",widths:[38,72]},
  controllers:{sheet:"CONTROLLERS",widths:[6,30,13,20,44,22,20,16,22,16,30,20],
    headers:["No.","Full name","Type","Aliases","Residential / Registered office address",
             "Nationality / Jurisdiction","ID / UEN no.","Date of birth",
             "Date became controller","Date ceased","Email address","Contact number"]},''',
'''/* RORC / ROND / RONS are laid out as the firm's own Register Template.xlsx (the
   19 columns AW keys and files, same wording and order), with the email address
   and contact number prescribed since 16 Jun 2025 added after Remarks. ROND and
   RONS then carry the nominator's particulars (reg 10 — the person for whom the
   director or member is a nominee), and RONS the shares held as nominee. Dates in
   these three sheets are DD/MM/YYYY as the template's headers ask. */
const REG_PERSON_COLS=["Individual (I) or Corporate (C)","Full Name / Entity Name of {who}",
  "Residential Address / Registered Address","Identity card number or passport number","Nationality",
  "Date of Birth (DD/MM/YYYY)","Aliases (if any)","UEN","Legal form of the {who}",
  "Jurisdiction which the {who} is formed","Statute which the {who} is formed or incorporated",
  "Corporate entity register of the jurisdiction in which the {who} is formed or incorporated, (if any)",
  "Date of becoming a {role} (DD/MM/YYYY)","Date of cessation as a {role} (DD/MM/YYYY)",
  "Date of Entry/Update","Changes (if applicable)","Notice Sent","Confirmation Received","Remarks",
  "Email Address","Contact Number"];
const REG_NOMINATOR_COLS=["Nominator — Individual (I) or Corporate (C)","Nominator — Full Name / Entity Name",
  "Nominator — Residential Address / Registered Address","Nominator — Identity card number or passport number",
  "Nominator — Nationality","Nominator — Date of Birth (DD/MM/YYYY)","Nominator — Aliases (if any)","Nominator — UEN",
  "Nominator — Legal form","Nominator — Jurisdiction formed","Nominator — Statute formed or incorporated under",
  "Nominator — Corporate entity register (if any)","Nominator — Email Address","Nominator — Contact Number"];
const RC={type:0,name:1,address:2,id:3,nat:4,dob:5,aliases:6,uen:7,legal:8,juris:9,statute:10,creg:11,
          became:12,ceased:13,entry:14,changes:15,notice:16,confirm:17,remarks:18,email:19,contact:20};
const NB=REG_PERSON_COLS.length;                       /* nominator block starts here */
const NC={type:0,name:1,address:2,id:3,nat:4,dob:5,aliases:6,uen:7,legal:8,juris:9,statute:10,creg:11,email:12,contact:13};
const NS_SHARES=NB+REG_NOMINATOR_COLS.length, NS_CLASS=NS_SHARES+1;
const regHeaders=(who,role)=>REG_PERSON_COLS.map(h=>h.replace(/\\{who\\}/g,who).replace(/\\{role\\}/g,role));
const REG_PERSON_W=[10,30,44,20,16,16,16,14,22,22,26,30,16,16,16,22,14,16,24,30,18];
const REG_NOMINATOR_W=[12,30,44,20,16,16,16,14,22,22,26,30,30,18];
/* DD/MM/YYYY from an ISO date, a "1 December 2026" date, or a DD/MM/YYYY already */
function dmy(v){
  const t=String(v==null?"":v).trim(); if(!t||t==="—")return "";
  if(/^\\d{2}\\/\\d{2}\\/\\d{4}$/.test(t))return t;
  let d=null;
  if(/^\\d{4}-\\d{2}-\\d{2}$/.test(t))d=new Date(t+"T00:00:00");
  else { const m=t.match(/^(\\d{1,2})\\s+([A-Za-z]+)\\s+(\\d{4})$/); if(m)d=new Date(`${m[2]} ${m[1]}, ${m[3]}`); else d=new Date(t); }
  if(!d||isNaN(d))return t;
  const p=n=>String(n).padStart(2,"0");
  return `${p(d.getDate())}/${p(d.getMonth()+1)}/${d.getFullYear()}`;
}
/* "1 December 2026" from DD/MM/YYYY (or anything fmtIso understands) — for the notices */
function longDate(v){
  const t=String(v==null?"":v).trim(); if(!t)return "";
  const m=t.match(/^(\\d{2})\\/(\\d{2})\\/(\\d{4})$/);
  return m?fmtIso(`${m[3]}-${m[2]}-${m[1]}`):(dfmt(t)||t);
}
const isCorp=x=>/^c/i.test(String(x||"").trim())||/^corp/i.test(String(x||"").trim());
/* one register row's person block from an intake-shaped object */
function personCells(p){
  const corp=isCorp(p.type||p.holder_type)||!!p.corp;
  return [corp?"C":"I",p.name||"",p.address||"",corp?"":(p.id_no||""),corp?"":(p.nationality||""),
    corp?"":dmy(p.dob),p.aliases&&p.aliases!=="—"?p.aliases:"",corp?(p.uen||p.id_no||""):"",
    corp?(p.legal_form||""):"",corp?(p.jurisdiction||p.nationality||""):"",corp?(p.statute||""):"",
    corp?(p.register_name||""):"",dmy(p.date_became),dmy(p.date_ceased),dmy(p.entry||p.date_became),
    p.changes||"",dmy(p.notice_sent),dmy(p.confirmation),p.remarks||"",p.email||"",p.contact||""];
}
function nominatorCells(x){
  const corp=isCorp(x.nominator_type);
  return [corp?"C":"I",x.nominator||"",x.nominator_address||"",corp?"":(x.nominator_id||""),
    corp?"":(x.nominator_nationality||""),corp?"":dmy(x.nominator_dob),x.nominator_aliases||"",
    corp?(x.nominator_id||""):"",corp?(x.nominator_legal_form||""):"",corp?(x.nominator_nationality||""):"",
    corp?(x.nominator_statute||""):"",corp?(x.nominator_register_name||""):"",x.nominator_email||"",x.nominator_contact||""];
}
/* and back again: a row → the intake-shaped object the builders and notices read */
function personOf(r){
  const corp=/^c/i.test(String(r[RC.type]||""));
  return {type:corp?"Corporate":"Individual",name:r[RC.name]||"",address:r[RC.address]||"",
    id_no:corp?(r[RC.uen]||""):(r[RC.id]||""),nationality:corp?(r[RC.juris]||""):(r[RC.nat]||""),
    dob:r[RC.dob]||"",aliases:r[RC.aliases]||"",legal_form:r[RC.legal]||"",jurisdiction:r[RC.juris]||"",
    statute:r[RC.statute]||"",register_name:r[RC.creg]||"",date_became:r[RC.became]||"",
    date_ceased:r[RC.ceased]||"",entry:r[RC.entry]||"",changes:r[RC.changes]||"",notice_sent:r[RC.notice]||"",
    confirmation:r[RC.confirm]||"",remarks:r[RC.remarks]||"",email:r[RC.email]||"",contact:r[RC.contact]||""};
}
function nominatorOf(r){
  const g=k=>r[NB+NC[k]]||"", corp=/^c/i.test(String(g("type")));
  return {nominator_type:corp?"Corporate":"Individual",nominator:g("name"),nominator_address:g("address"),
    nominator_id:corp?g("uen"):g("id"),nominator_nationality:corp?g("juris"):g("nat"),nominator_dob:g("dob"),
    nominator_aliases:g("aliases"),nominator_legal_form:g("legal"),nominator_statute:g("statute"),
    nominator_register_name:g("creg"),nominator_email:g("email"),nominator_contact:g("contact")};
}
const BOOK={
  company:{sheet:"COMPANY",widths:[38,72]},
  controllers:{sheet:"RORC",widths:REG_PERSON_W,
    headers:regHeaders("controller","controller")},''')
rep('''  nd:{sheet:"NOMINEE DIRECTORS",widths:[6,32,22,30,44,26,22,16],
    headers:["No.","Nominee director name","ID / passport no.","Nominator name","Nominator address",
             "Nominator nationality / jurisdiction","Date became nominee","Date ceased"]},
  ns:{sheet:"NOMINEE SHAREHOLDERS",widths:[6,32,20,16,12,30,44,22,16],
    headers:["No.","Nominee shareholder name","ID / UEN no.","No. of shares held","Class",
             "Nominator name","Nominator address","Date became nominee","Date ceased"]},''',
'''  nd:{sheet:"ROND",widths:REG_PERSON_W.concat(REG_NOMINATOR_W),
    headers:regHeaders("Nominee","Nominee Director").concat(REG_NOMINATOR_COLS)},
  ns:{sheet:"RONS",widths:REG_PERSON_W.concat(REG_NOMINATOR_W,[16,14]),
    headers:regHeaders("Nominee","Nominee Shareholder").concat(REG_NOMINATOR_COLS,["No. of shares held as nominee","Class of shares"])},''')

# ───────────────────────── 3. Part 1 book builder rows
rep('''  const ctrls=(d.controllers||[]).map((x,i)=>{
    const corp=String(x.type||"Individual").toLowerCase().startsWith("corp");
    return [i+1,x.name||"",corp?"Corporate":"Individual",x.aliases||"—",x.address||"",
            x.nationality||"—",x.id_no||"",corp?"—":(dfmt(x.dob)||"—"),
            x.date_became||inc||"—",x.date_ceased||"—",x.email||"",x.contact||""];
  });
  const rdsRows=rdsSeed(d,inc);
  const nd=d.nominee_director||{}, ns=d.nominee_shareholder||{};
  const ndRows=(nd.name||nd.required)?[[1,nd.name||"",nd.id_no||"",nd.nominator||"—",
      nd.nominator_address||"—",nd.nominator_nationality||"—",nd.date_became||inc||"—",
      nd.date_ceased||"—"]]:[];
  const nsRows=(ns.name||ns.required)?[[1,ns.name||"",ns.id_no||"",ns.shares?nfmt(ns.shares):"—",
      ns.class||"ORDINARY",ns.nominator||"—",ns.nominator_address||"—",
      ns.date_became||inc||"—",ns.date_ceased||"—"]]:[];''',
'''  const ctrls=regRowsOf(d,inc).controllers, ndRows=regRowsOf(d,inc).nd, nsRows=regRowsOf(d,inc).ns;
  const rdsRows=rdsSeed(d,inc);''')
rep('''function buildRegisterBook(d,ref){''',
'''/* The three register sheets from the intake — shared by the pack's book and the
   Part 2 "attach the intake" path, so the two never disagree on a column. */
function regRowsOf(d,inc){
  const notice=d.pack_date||"";
  const controllers=(d.controllers||[]).map(x=>personCells(Object.assign({},x,{
    date_became:x.date_became||inc,notice_sent:x.notice_sent||notice,
    remarks:x.remarks||((x.date_became||inc)?"Controller on incorporation":"")})));
  const nd=d.nominee_director||{}, ns=d.nominee_shareholder||{};
  const ndRows=(nd.name||nd.required)?[personCells(Object.assign({},nd,{type:"Individual",date_became:nd.date_became||inc,
      remarks:nd.remarks||"Nominee director provided by Assembly Works"})).concat(nominatorCells(nd))]:[];
  const nsRows=(ns.name||ns.required)?[personCells(Object.assign({},ns,{type:ns.holder_type||"Individual",date_became:ns.date_became||inc}))
      .concat(nominatorCells(ns),[ns.shares?nfmt(ns.shares):"",ns.class||"ORDINARY"])]:[];
  return {controllers:controllers,nd:ndRows,ns:nsRows};
}
function buildRegisterBook(d,ref){''')

# ───────────────────────── 4. Part 2: bookOf (attach path)
rep('''  const rows=(which)=>{
    const nd=d.nominee_director||{}, ns=d.nominee_shareholder||{};
    if(which==="controllers")return (d.controllers||[]).map((x,i)=>{
      const corp=String(x.type||"Individual").toLowerCase().startsWith("corp");
      return [String(i+1),x.name||"",corp?"Corporate":"Individual",x.aliases||"—",x.address||"",
              x.nationality||"—",x.id_no||"",corp?"—":(dfmt(x.dob)||"—"),
              x.date_became||inc||"—",x.date_ceased||"—",x.email||"",x.contact||""];});
    if(which==="nd")return (nd.name||nd.required)?[["1",nd.name||"",nd.id_no||"",nd.nominator||"—",
      nd.nominator_address||"—",nd.nominator_nationality||"—",nd.date_became||inc||"—",
      nd.date_ceased||"—"]]:[];
    return (ns.name||ns.required)?[["1",ns.name||"",ns.id_no||"",ns.shares?nfmt(ns.shares):"—",ns.class||"ORDINARY",
      ns.nominator||"—",ns.nominator_address||"—",ns.date_became||inc||"—",ns.date_ceased||"—"]]:[];
  };''',
'''  const rr=regRowsOf(d,inc);
  const rows=(which)=>rr[which].map(r=>r.map(v=>String(v==null?"":v)));''')

# ───────────────────────── 5. Part 2: readers / writers by column map
rep('''  return rows.map((r,i)=>({i:i,name:String(r[1]||""),ceased:String(r[9]||"").trim()}))
             .filter(r=>r.name&&r.name!=="—"&&(!r.ceased||r.ceased==="—"));
}
function rorcProposal(plan,date){''',
'''  return rows.map((r,i)=>({i:i,name:String(r[RC.name]||""),ceased:String(r[RC.ceased]||"").trim()}))
             .filter(r=>r.name&&r.name!=="—"&&(!r.ceased||r.ceased==="—"));
}
function rorcProposal(plan,date){''')
rep('''    rows[o.i][9]=p.date; done.push("ceased "+rows[o.i][1]);
  });
  p.add.forEach(h=>{
    if(S.rorcOff.has(rorcKey("add",h.name)))return;
    const corp=/UEN|Company/i.test(h.idtype||"");
    rows.push([String(rows.length+1),h.name,corp?"Corporate":"Individual","—",
               h.address||"","",h.idno||"","—",p.date,"—","",""]);
    done.push("added "+h.name);
  });''',
'''    rows[o.i][RC.ceased]=dmy(p.date); rows[o.i][RC.entry]=dmy(today()); rows[o.i][RC.changes]="Ceased "+dmy(p.date);
    done.push("ceased "+rows[o.i][RC.name]);
  });
  p.add.forEach(h=>{
    if(S.rorcOff.has(rorcKey("add",h.name)))return;
    const corp=/UEN|Company/i.test(h.idtype||"");
    rows.push(personCells({type:corp?"Corporate":"Individual",name:h.name,address:h.address||"",id_no:h.idno||"",
      date_became:p.date,entry:today(),remarks:"Added on a share movement — nationality, date of birth, email and contact to be confirmed by s386AG notice"}));
    done.push("added "+h.name);
  });''')
rep('''const NOM={nd:{cease:7,label:"Register of Nominee Directors",reg:"rond"},
           ns:{cease:8,label:"Register of Nominee Shareholders",reg:"rons"}};
function openNominees(which){
  const rows=bookRows(which); if(!rows)return null;
  const cc=NOM[which].cease;
  return rows.map((r,i)=>({i:i,name:String(r[1]||""),ceased:String(r[cc]||"").trim()}))''',
'''const NOM={nd:{cease:RC.ceased,label:"Register of Nominee Directors",reg:"rond"},
           ns:{cease:RC.ceased,label:"Register of Nominee Shareholders",reg:"rons"}};
function openNominees(which){
  const rows=bookRows(which); if(!rows)return null;
  const cc=NOM[which].cease;
  return rows.map((r,i)=>({i:i,name:String(r[RC.name]||""),ceased:String(r[cc]||"").trim()}))''')
rep('''        out[spec.reg].add.push({name:name,idno:h.idno||"",
          shares:mine.length?nfmt(mine.reduce((a,x)=>a+Number(x.vals.shares||0),0)):"",
          class:mine.length?(mine[0].vals.class||"ORDINARY"):"ORDINARY",
          nominator:h.nominator||"",nominator_address:h.nominator_address||"",
          nominator_nationality:h.nominator_nationality||""});''',
'''        out[spec.reg].add.push({name:name,idno:h.idno||"",idtype:h.idtype||"",address:h.address||"",
          shares:mine.length?nfmt(mine.reduce((a,x)=>a+Number(x.vals.shares||0),0)):"",
          class:mine.length?(mine[0].vals.class||"ORDINARY"):"ORDINARY",
          nominator:h.nominator||"",nominator_address:h.nominator_address||"",
          nominator_nationality:h.nominator_nationality||"",nominator_id:h.nominator_id||"",
          nominator_dob:h.nominator_dob||"",nominator_email:h.nominator_email||"",nominator_contact:h.nominator_contact||"",
          nominator_type:h.nominator_type||"Individual"});''')
rep('''      rows[o.i][NOM[which].cease]=prop.date;
      done.push(NOM[which].label+": ceased "+rows[o.i][1]); touched=true;
    });
    prop[which].add.forEach(h=>{
      if(S.nomOff.has(nomKey("add",which,h.name)))return;
      rows.push(which==="nd"
        ?[String(rows.length+1),h.name,h.idno||"",h.nominator||"—",
          h.nominator_address||"—",h.nominator_nationality||"—",prop.date,"—"]
        :[String(rows.length+1),h.name,h.idno||"",h.shares||"—",h.class||"ORDINARY",
          h.nominator||"—",h.nominator_address||"—",prop.date,"—"]);''',
'''      rows[o.i][NOM[which].cease]=dmy(prop.date); rows[o.i][RC.entry]=dmy(today()); rows[o.i][RC.changes]="Ceased "+dmy(prop.date);
      done.push(NOM[which].label+": ceased "+rows[o.i][RC.name]); touched=true;
    });
    prop[which].add.forEach(h=>{
      if(S.nomOff.has(nomKey("add",which,h.name)))return;
      const corp=which==="ns"&&/UEN|Company/i.test(h.idtype||"");
      const person=personCells({type:corp?"Corporate":"Individual",name:h.name,id_no:h.idno||"",address:h.address||"",
        date_became:prop.date,entry:today(),remarks:which==="nd"?"Appointed as nominee director":"Nominee shareholder on a share movement"});
      rows.push(which==="nd"?person.concat(nominatorCells(h))
                            :person.concat(nominatorCells(h),[h.shares||"",h.class||"ORDINARY"]));''')
rep('''  const ctrls=(bookRows("controllers")||[]).map(r=>({
    name:r[1],type:r[2],aliases:r[3],address:r[4],nationality:r[5],
    id_no:r[6],dob:r[7],date_became:r[8],date_ceased:r[9],email:r[10]||"",contact:r[11]||""}));''',
'''  const ctrls=(bookRows("controllers")||[]).map(r=>personOf(r));''')
rep('''  const nds=(bookRows("nd")||[]).map(r=>({
    name:r[1],id_no:r[2],nominator:r[3],nominator_address:r[4],
    nominator_nationality:r[5],date_became:r[6],date_ceased:r[7]}));
  const nss=(bookRows("ns")||[]).map(r=>({
    name:r[1],id_no:r[2],shares:r[3],class:r[4],nominator:r[5],
    nominator_address:r[6],date_became:r[7],date_ceased:r[8]}));''',
'''  const nds=(bookRows("nd")||[]).map(r=>Object.assign(personOf(r),nominatorOf(r)));
  const nss=(bookRows("ns")||[]).map(r=>Object.assign(personOf(r),nominatorOf(r),{shares:r[NS_SHARES]||"",class:r[NS_CLASS]||"ORDINARY"}));''')
rep('''`regardless, so this is a prompt, not a verdict. Edit the <span class="mono">CONTROLLERS</span> `+''',
    '''`regardless, so this is a prompt, not a verdict. Edit the <span class="mono">RORC</span> `+''')

# ───────────────────────── 6. loading: accept old sheet names, migrate old shapes, rewrite headers
rep('''  const readAux=async()=>({company:await auxOf("COMPANY"),controllers:await auxOf("CONTROLLERS"),
              nd:await auxOf("NOMINEE DIRECTORS"),ns:await auxOf("NOMINEE SHAREHOLDERS"),
              rds:await auxOf("DIRECTORS SHAREHOLDINGS"),history:await auxOf("HISTORY")});''',
'''  const auxAny=async(...names)=>{ for(const n of names){ const r=await auxOf(n); if(r)return r; } return null; };
  const readAux=async()=>{
    const b={company:await auxOf("COMPANY"),controllers:await auxAny("RORC","CONTROLLERS"),
              nd:await auxAny("ROND","NOMINEE DIRECTORS"),ns:await auxAny("RONS","NOMINEE SHAREHOLDERS"),
              rds:await auxOf("DIRECTORS SHAREHOLDINGS"),history:await auxOf("HISTORY")};
    migrateRegisterSheets(b); return b; };''')
rep('''function writeSheetRows(state,sh){
  const doc=sh.doc, sd=kids(doc,"sheetData")[0];
  if(!sd)return false;
  const rowNodes=kids(doc,"row");
  const dataNodes=rowNodes.slice(1);''',
'''/* A company workbook written before 9 Nov 2026 has the old 12 / 8 / 9-column
   sheets (CONTROLLERS, NOMINEE DIRECTORS, NOMINEE SHAREHOLDERS). Read those rows
   into the firm-template shape once, mark the sheet dirty so the next generate
   writes it out in the new shape (header row included). */
function migrateRegisterSheets(b){
  const H=hdr=>hdr.map(normHead);
  const old=sh=>sh&&sh.headers&&normHead(sh.headers[0])==="no";
  if(old(b.controllers)){
    const h=H(b.controllers.headers), at=(r,n)=>{const j=h.indexOf(normHead(n));return j<0?"":String(r[j]||"");};
    const clean=v=>v==="—"?"":v;
    b.controllers.rows=b.controllers.rows.map(r=>personCells({type:at(r,"Type"),name:at(r,"Full name"),aliases:clean(at(r,"Aliases")),
      address:at(r,"Residential / Registered office address"),nationality:clean(at(r,"Nationality / Jurisdiction")),id_no:at(r,"ID / UEN no."),
      dob:clean(at(r,"Date of birth")),date_became:clean(at(r,"Date became controller")),date_ceased:clean(at(r,"Date ceased")),
      email:at(r,"Email address"),contact:at(r,"Contact number"),remarks:"Carried over from the earlier register layout"}));
    b.controllers.headers=BOOK.controllers.headers.slice(); b.controllers.dirty=true; b.controllers.headerDirty=true; b.controllers.name=BOOK.controllers.sheet;
  }
  if(old(b.nd)){
    const h=H(b.nd.headers), at=(r,n)=>{const j=h.indexOf(normHead(n));return j<0?"":String(r[j]||"");}, clean=v=>v==="—"?"":v;
    b.nd.rows=b.nd.rows.map(r=>personCells({type:"Individual",name:at(r,"Nominee director name"),id_no:at(r,"ID / passport no."),
        date_became:clean(at(r,"Date became nominee")),date_ceased:clean(at(r,"Date ceased")),remarks:"Carried over from the earlier register layout"})
      .concat(nominatorCells({nominator:clean(at(r,"Nominator name")),nominator_address:clean(at(r,"Nominator address")),nominator_nationality:clean(at(r,"Nominator nationality / jurisdiction"))})));
    b.nd.headers=BOOK.nd.headers.slice(); b.nd.dirty=true; b.nd.headerDirty=true;
  }
  if(old(b.ns)){
    const h=H(b.ns.headers), at=(r,n)=>{const j=h.indexOf(normHead(n));return j<0?"":String(r[j]||"");}, clean=v=>v==="—"?"":v;
    b.ns.rows=b.ns.rows.map(r=>personCells({type:/UEN|Company/i.test(at(r,"ID / UEN no."))?"Individual":"Individual",name:at(r,"Nominee shareholder name"),id_no:at(r,"ID / UEN no."),
        date_became:clean(at(r,"Date became nominee")),date_ceased:clean(at(r,"Date ceased")),remarks:"Carried over from the earlier register layout"})
      .concat(nominatorCells({nominator:clean(at(r,"Nominator name")),nominator_address:clean(at(r,"Nominator address"))}),[clean(at(r,"No. of shares held")),at(r,"Class")||"ORDINARY"]));
    b.ns.headers=BOOK.ns.headers.slice(); b.ns.dirty=true; b.ns.headerDirty=true;
  }
}
function writeSheetRows(state,sh){
  const doc=sh.doc, sd=kids(doc,"sheetData")[0];
  if(!sd)return false;
  const rowNodes=kids(doc,"row");
  if(sh.headerDirty&&rowNodes[0]){
    /* the header row is rewritten only when the sheet changed shape */
    const hn=rowNodes[0]; const first=Array.from(hn.childNodes).find(c=>c.nodeType===1&&c.localName==="c");
    const hs=first?first.getAttribute("s"):null;
    (sh.headers||[]).forEach((h,ci)=>{ const cell=findOrMakeCell(hn,ci,doc,hs); writeCell(cell,doc,String(h),"s"); });
    Array.from(hn.childNodes).filter(c=>c.nodeType===1&&c.localName==="c"&&refCol(c.getAttribute("r"))>=(sh.headers||[]).length).forEach(c=>hn.removeChild(c));
    sh.headerDirty=false;
  }
  const dataNodes=rowNodes.slice(1);''')
rep('''  const dim=kids(doc,"dimension")[0];
  if(dim)dim.setAttribute("ref","A1:"+colLetter(Math.max(headers.length,1))+(sh.rows.length+1));
  (sh.zip||state.zip).file(sh.path,new XMLSerializer().serializeToString(doc));
  return true;
}''',
'''  const dim=kids(doc,"dimension")[0];
  if(dim)dim.setAttribute("ref","A1:"+colLetter(Math.max(headers.length,1))+(sh.rows.length+1));
  /* a migrated sheet is also renamed to the firm's sheet name */
  (sh.zip||state.zip).file(sh.path,new XMLSerializer().serializeToString(doc));
  return true;
}''')

# ───────────────────────── 7. Part 2 case form: nominator particulars
rep('''        `<div class="wide"><label>Nominator — full name</label><input id="${id}_nomname"></div>`+
        `<div class="wide"><label>Nominator address</label><input id="${id}_nomaddr"></div>`+
        `<div class="wide"><label>Nominator nationality / jurisdiction</label>`+
          `<input id="${id}_nomnat"></div></div></div>`;''',
'''        `<div><label>Nominator — individual or corporate?</label><select id="${id}_nomtype"><option>Individual</option><option>Corporate</option></select></div>`+
        `<div class="wide"><label>Nominator — full name</label><input id="${id}_nomname"></div>`+
        `<div><label>Nominator ID / passport / UEN no.</label><input id="${id}_nomid"></div>`+
        `<div><label>Nominator nationality / jurisdiction</label><input id="${id}_nomnat"></div>`+
        `<div><label>Nominator date of birth</label><input id="${id}_nomdob" placeholder="12 March 1985"></div>`+
        `<div><label>Nominator email</label><input id="${id}_nomemail"></div>`+
        `<div><label>Nominator contact number</label><input id="${id}_nomcontact"></div>`+
        `<div class="wide"><label>Nominator address</label><input id="${id}_nomaddr"></div>`+
        `</div></div>`;''')
rep('''              nominator:val("_nomname"),nominator_address:val("_nomaddr"),
              nominator_nationality:val("_nomnat")};''',
'''              nominator:val("_nomname"),nominator_address:val("_nomaddr"),
              nominator_nationality:val("_nomnat"),nominator_id:val("_nomid"),nominator_dob:val("_nomdob"),
              nominator_email:val("_nomemail"),nominator_contact:val("_nomcontact"),
              nominator_type:g("_nomtype")?g("_nomtype").value:"Individual"};''')
rep('''      ["_name","_idno","_addr","_nomname","_nomaddr","_nomnat"].forEach(s=>{''',
    '''      ["_name","_idno","_addr","_nomname","_nomaddr","_nomnat","_nomid","_nomdob","_nomemail","_nomcontact"].forEach(s=>{''')

# ───────────────────────── 8. notices 13 / 14 and document 00
rep('''           ["Nominator — name",nd.nominator||""],["Nominator — ID / UEN",nd.nominator_id||""],["Nominator — nationality / jurisdiction",nd.nominator_nationality||""],["Nominator — address",nd.nominator_address||""]])''',
'''           ["Nominator — name",nd.nominator||""],["Nominator — individual / corporate",nd.nominator_type||"Individual"],["Nominator — ID / passport / UEN",nd.nominator_id||""],["Nominator — nationality / jurisdiction",nd.nominator_nationality||""],["Nominator — date of birth",longDate(nd.nominator_dob)||""],["Nominator — address",nd.nominator_address||""],["Nominator — email address",nd.nominator_email||""],["Nominator — contact number",nd.nominator_contact||""]])''')
rep('''           ["Nominator — name",ns.nominator||""],["Nominator — address",ns.nominator_address||""]])''',
'''           ["Nominator — name",ns.nominator||""],["Nominator — individual / corporate",ns.nominator_type||"Individual"],["Nominator — ID / passport / UEN",ns.nominator_id||""],["Nominator — nationality / jurisdiction",ns.nominator_nationality||""],["Nominator — date of birth",longDate(ns.nominator_dob)||""],["Nominator — address",ns.nominator_address||""],["Nominator — email address",ns.nominator_email||""],["Nominator — contact number",ns.nominator_contact||""]])''')
rep('''["Address",nd.address||""],["Date became a nominee director",nd.date_became||inc||""],''',
    '''["Address",nd.address||""],["Date became a nominee director",longDate(nd.date_became)||inc||""],''')
rep('''["Date became a nominee shareholder",ns.date_became||inc||""],''',
    '''["Date became a nominee shareholder",longDate(ns.date_became)||inc||""],''')
rep('''      ["Authorised person who instructs the nominee",nd.nominator],
      ["Authorised person identification number",nd.nominator_id],
      ["Authorised person address",nd.nominator_address]
    ])+para("",{after:80});''',
'''      ["Nominee director date of birth",dfmt(nd.dob)||"—"],
      ["Nominee director email / contact",[nd.email,nd.contact].filter(Boolean).join(" / ")||"—"],
      ["Authorised person who instructs the nominee",nd.nominator],
      ["Authorised person — individual or corporate",nd.nominator_type||"Individual"],
      ["Authorised person identification number",nd.nominator_id],
      ["Authorised person nationality / jurisdiction",nd.nominator_nationality],
      ["Authorised person date of birth",dfmt(nd.nominator_dob)||"—"],
      ["Authorised person address",nd.nominator_address],
      ["Authorised person email address",nd.nominator_email||"—"],
      ["Authorised person contact number",nd.nominator_contact||"—"]
    ])+para("",{after:80});''')
rep('''      ["Class of shares",ns.class],["Nominator name",ns.nominator],["Nominator address",ns.nominator_address]
    ])+para("",{after:80});''',
'''      ["Class of shares",ns.class],["Nominator name",ns.nominator],["Nominator — individual or corporate",ns.nominator_type||"Individual"],
      ["Nominator ID / passport / UEN number",ns.nominator_id||"—"],["Nominator nationality / jurisdiction",ns.nominator_nationality||"—"],
      ["Nominator date of birth",dfmt(ns.nominator_dob)||"—"],["Nominator address",ns.nominator_address],
      ["Nominator email address",ns.nominator_email||"—"],["Nominator contact number",ns.nominator_contact||"—"]
    ])+para("",{after:80});''')
io.open(P,"w",encoding="utf-8",newline="").write(s); print("patched")
