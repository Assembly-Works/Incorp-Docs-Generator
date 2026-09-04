/* ============================================================================
   Assembly Works — in-browser incorporation document engine
   Runs entirely client-side. Merges the embedded .docx templates, builds the
   share certificates, statutory registers and cover sheet, zips the whole
   populated pack and downloads it. No server, no Python.
   Depends on: JSZip (inlined) and window.TEMPLATES (base64 docx map).
   Consumes window.collect() from the form UI.
============================================================================ */
(function(){
const WNS="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XMLNS="http://www.w3.org/XML/1998/namespace";
const NAVY="1F3355", GREY="888888";

const SECRETARY_DIR={
  "LOO YUN HAW, JONATHAN":{nric:"S8809748C",address:"133, NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413",nationality:"SINGAPOREAN"},
  "YEO SHINING":{nric:"S9117160J",address:"133, NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413",nationality:"SINGAPOREAN"}
};
const FORM45B_CURRENT={name:"LOO YUN HAW, JONATHAN",nric:"S8809748C",address:"133, NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413",nationality:"SINGAPOREAN"};
const ID_LABELS={NRIC:"NRIC No.",FIN:"FIN No.",PASSPORT:"Passport No.",UEN:"UEN",COMPANY:"Company No."};

/* template file -> [output pattern, ref suffix] */
const PACK=[
  {id:"engagement",file:"Engagement Letter - r3.docx",out:"01 - Engagement Letter ({c}).docx",suffix:"A"},
  {id:"form45",file:"Form 45 - Consent to act as Director.docx",out:"02 - Form 45 - Consent to act as Director ({c}).docx",suffix:"B",perDirector:true},
  {id:"form45b",file:"Form 45B - Consent to act as Secretary.docx",out:"03 - Form 45B - Consent to act as Secretary ({c}).docx",suffix:"C",form45b:true},
  {id:"firstdir",file:"Resolutions Passed at First Director's Meeting.docx",out:"04 - First Director's Meeting Resolutions ({c}).docx",suffix:"D"},
  {id:"dirreso",file:"Director Reso (written means).docx",out:"05 - Director Reso ({c}).docx",suffix:"E"},
  {id:"memreso",file:"Member Reso (written means).docx",out:"06 - Member Reso ({c}).docx",suffix:"F"},
  {id:"rorc",file:"RORC Notice - New r1.docx",out:"07 - RORC Notice ({c}).docx",suffix:"G"},
  {id:"nominee",file:"Nominee Director Agreement - r4.docx",out:"08 - Nominee Director Agreement ({c}).docx",suffix:"H",nomineeOnly:true}
];

/* ---------- helpers ---------- */
function esc(s){return (s==null?"":(""+s)).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");}
function sani(s){return (s||"").replace(/[<>:"/\\|?*\x00-\x1f]/g,"").replace(/\s+/g," ").replace(/[. ]+$/,"").trim();}
function join(names){names=names.filter(Boolean);if(names.length<=1)return names[0]||"";if(names.length===2)return names.join(" and ");return names.slice(0,-1).join(", ")+", and "+names[names.length-1];}
function nfmt(n){const v=Number(n);return isNaN(v)?(n||""):v.toLocaleString("en-US");}

/* ---------- DOCX merge (mirrors the python merge_engine) ---------- */
function replaceFldSimple(doc,values){
  const flds=doc.getElementsByTagNameNS(WNS,"fldSimple");
  for(const fld of Array.from(flds)){
    const instr=fld.getAttributeNS(WNS,"instr")||"";
    const m=instr.match(/MERGEFIELD\s+"?([^"\s\\]+)/); if(!m)continue;
    const name=m[1]; if(!(name in values))continue;
    const ts=fld.getElementsByTagNameNS(WNS,"t"); if(!ts.length)continue;
    ts[0].textContent=values[name]; ts[0].setAttributeNS(XMLNS,"xml:space","preserve");
    for(let i=1;i<ts.length;i++)ts[i].textContent="";
  }
}
function replaceComplex(doc,values){
  const ps=doc.getElementsByTagNameNS(WNS,"p");
  for(const p of Array.from(ps)){
    const runs=Array.from(p.childNodes).filter(n=>n.namespaceURI===WNS&&n.localName==="r");
    let i=0;
    while(i<runs.length){
      const fcs=Array.from(runs[i].getElementsByTagNameNS(WNS,"fldChar"));
      if(fcs.some(fc=>fc.getAttributeNS(WNS,"fldCharType")==="begin")){
        let instr="",sep=null,end=null;
        for(let j=i;j<runs.length;j++){
          for(const it of Array.from(runs[j].getElementsByTagNameNS(WNS,"instrText")))instr+=(it.textContent||"");
          for(const fc of Array.from(runs[j].getElementsByTagNameNS(WNS,"fldChar"))){
            const ft=fc.getAttributeNS(WNS,"fldCharType");
            if(ft==="separate"&&sep===null)sep=j; else if(ft==="end"&&end===null){end=j;break;}
          }
          if(end!==null)break;
        }
        if(end!==null&&sep!==null&&sep<end){
          const m=instr.match(/MERGEFIELD\s+"?([^"\s\\]+)/);
          if(m&&(m[1] in values)){
            const val=values[m[1]];let wrote=false;
            for(let j=sep+1;j<end;j++){
              for(const t of Array.from(runs[j].getElementsByTagNameNS(WNS,"t"))){
                t.textContent=wrote?"":val;
                if(!wrote)t.setAttributeNS(XMLNS,"xml:space","preserve");
                wrote=true;
              }
            }
          }
          i=end+1;continue;
        }
      }
      i++;
    }
  }
}
function applyTextReplacements(doc,reps){
  if(!reps)return;
  const ps=doc.getElementsByTagNameNS(WNS,"p");
  for(const p of Array.from(ps)){
    const ts=Array.from(p.getElementsByTagNameNS(WNS,"t")); if(!ts.length)continue;
    for(const oldS of Object.keys(reps)){
      const newS=reps[oldS]; if(!oldS)continue;
      let texts=ts.map(t=>t.textContent||""); let full=texts.join("");
      if(!full.includes(oldS))continue;
      let offsets=[],pos=0; for(const tx of texts){offsets.push([pos,pos+tx.length]);pos+=tx.length;}
      let spans=[],idx=full.indexOf(oldS);
      while(idx!==-1){spans.push([idx,idx+oldS.length]);idx=full.indexOf(oldS,idx+oldS.length);}
      let nt=texts.slice();
      for(let s=spans.length-1;s>=0;s--){
        const[st,en]=spans[s];let placed=false;
        for(let ri=0;ri<offsets.length;ri++){
          const[os,oe]=offsets[ri]; if(oe<=st||os>=en)continue;
          const ls=Math.max(0,st-os),le=Math.min(oe-os,en-os),cur=nt[ri];
          if(!placed){nt[ri]=cur.slice(0,ls)+newS+cur.slice(le);placed=true;}
          else{nt[ri]=cur.slice(0,ls)+cur.slice(le);}
        }
      }
      for(let ri=0;ri<ts.length;ri++){ts[ri].textContent=nt[ri];ts[ri].setAttributeNS(XMLNS,"xml:space","preserve");}
    }
  }
}
function stampRef(doc,refText){
  const bodies=doc.getElementsByTagNameNS(WNS,"body"); if(!bodies.length)return;
  const body=bodies[0];
  const xml=`<w:p xmlns:w="${WNS}"><w:pPr><w:jc w:val="right"/><w:spacing w:before="120"/></w:pPr><w:r><w:rPr><w:i/><w:color w:val="${GREY}"/><w:sz w:val="14"/></w:rPr><w:t xml:space="preserve">${esc(refText)}</w:t></w:r></w:p>`;
  const node=doc.importNode(new DOMParser().parseFromString(xml,"application/xml").documentElement,true);
  let sect=null;
  for(const ch of Array.from(body.childNodes)){ if(ch.namespaceURI===WNS&&ch.localName==="sectPr")sect=ch; }
  if(sect)body.insertBefore(node,sect); else body.appendChild(node);
}
async function mergeDocx(b64,values,textReps,refText){
  const zip=await JSZip.loadAsync(b64,{base64:true});
  const re=/^word\/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$/;
  for(const n of Object.keys(zip.files)){
    if(!re.test(n))continue;
    const xml=await zip.file(n).async("string");
    const doc=new DOMParser().parseFromString(xml,"application/xml");
    replaceFldSimple(doc,values); replaceComplex(doc,values);
    if(textReps)applyTextReplacements(doc,textReps);
    if(refText&&n==="word/document.xml")stampRef(doc,refText);
    zip.file(n,new XMLSerializer().serializeToString(doc));
  }
  return zip.generateAsync({type:"uint8array"});
}
async function templateText(b64){
  const zip=await JSZip.loadAsync(b64,{base64:true});
  const xml=await zip.file("word/document.xml").async("string");
  const doc=new DOMParser().parseFromString(xml,"application/xml");
  const ps=doc.getElementsByTagNameNS(WNS,"p");
  return Array.from(ps).map(p=>Array.from(p.getElementsByTagNameNS(WNS,"t")).map(t=>t.textContent||"").join("")).join("\n");
}
async function form45bReps(values,b64){
  const reps={};
  const nc=(values.Company_Name||"").trim();
  if(nc){
    const txt=await templateText(b64);
    const line=txt.split("\n").find(l=>/Name of Company/i.test(l));
    if(line){const m=line.match(/Name of Company\s*:\s*(.+?)\s*$/i);const cur=m?m[1].trim():null;
      if(cur&&cur.toLowerCase()!=="name"&&cur!==nc)reps[cur]=nc;}
  }
  const sn=(values.Secretary_Name||"").trim(),sec=SECRETARY_DIR[sn];
  if(sec){const c=FORM45B_CURRENT;
    if(c.name!==sn)reps[c.name]=sn;
    if(c.nric!==sec.nric)reps[c.nric]=sec.nric;
    if(c.address!==sec.address)reps[c.address]=sec.address;
    if(c.nationality!==sec.nationality)reps[c.nationality]=sec.nationality;
  } else if(sn&&sn!==FORM45B_CURRENT.name){reps[FORM45B_CURRENT.name]=sn;}
  return Object.keys(reps).length?reps:null;
}
/* Form 45: address / ID / nationality are hardcoded text in the template
   (left over from the last manual edit). Detect the current values and
   replace them with this director's intake details. */
async function form45Reps(dir,b64){
  dir=dir||{};
  const txt=await templateText(b64);
  const lines=txt.split("\n");
  const cur=label=>{
    const ln=lines.find(x=>x.trim().startsWith(label)); if(!ln)return null;
    const v=ln.slice(ln.indexOf(label)+label.length).replace(/^[:\s]+/,"").trim();
    return v||null;
  };
  const reps={};
  const a=cur("Address");        if(a&&dir.address&&a!==dir.address)reps[a]=dir.address;
  const n=cur("NRIC/Passport No");if(n&&dir.id_no&&n!==dir.id_no)reps[n]=dir.id_no;
  const nat=cur("Nationality");  if(nat&&dir.nationality&&nat.toUpperCase()!==dir.nationality.toUpperCase())reps[nat]=dir.nationality.toUpperCase();
  return Object.keys(reps).length?reps:null;
}

/* ---------- build docx from scratch (registers + cover) ---------- */
function cell(text,opt,w){opt=opt||{};
  const rpr=`<w:rPr>${opt.bold?"<w:b/>":""}${opt.size?`<w:sz w:val="${Math.round(opt.size*2)}"/>`:""}${opt.white?'<w:color w:val="FFFFFF"/>':""}</w:rPr>`;
  const shd=opt.fill?`<w:shd w:val="clear" w:color="auto" w:fill="${opt.fill}"/>`:"";
  const tcw=w?`<w:tcW w:w="${w}" w:type="dxa"/>`:"";
  return `<w:tc><w:tcPr>${tcw}${shd}</w:tcPr><w:p><w:pPr><w:spacing w:after="20"/></w:pPr><w:r>${rpr}<w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p></w:tc>`;
}
function table(headers,rows,widths){
  const b=`<w:tblBorders><w:top w:val="single" w:sz="4" w:color="BBBBBB"/><w:left w:val="single" w:sz="4" w:color="BBBBBB"/><w:bottom w:val="single" w:sz="4" w:color="BBBBBB"/><w:right w:val="single" w:sz="4" w:color="BBBBBB"/><w:insideH w:val="single" w:sz="4" w:color="BBBBBB"/><w:insideV w:val="single" w:sz="4" w:color="BBBBBB"/></w:tblBorders>`;
  const grid="<w:tblGrid>"+(widths||headers.map(()=>1400)).map(w=>`<w:gridCol w:w="${w}"/>`).join("")+"</w:tblGrid>";
  const hr="<w:tr>"+headers.map((h,i)=>cell(h,{bold:true,fill:NAVY,white:true,size:8.5},widths?widths[i]:0)).join("")+"</w:tr>";
  const br=rows.map(r=>"<w:tr>"+r.map((c,i)=>cell(c==null?"":String(c),{size:8.5},widths?widths[i]:0)).join("")+"</w:tr>").join("");
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${b}</w:tblPr>${grid}${hr}${br}</w:tbl>`;
}
function para(text,opt){opt=opt||{};
  const rpr=`<w:rPr>${opt.bold?"<w:b/>":""}${opt.italic?"<w:i/>":""}${opt.size?`<w:sz w:val="${Math.round(opt.size*2)}"/>`:""}${opt.color?`<w:color w:val="${opt.color}"/>`:""}</w:rPr>`;
  const ppr=`<w:pPr>${opt.align?`<w:jc w:val="${opt.align}"/>`:""}<w:spacing w:after="${opt.after!=null?opt.after:80}"/></w:pPr>`;
  return `<w:p>${ppr}<w:r>${rpr}<w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p>`;
}
function buildDocx(bodyXml,landscape){
  const sect=landscape
    ?`<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>`
    :`<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr>`;
  const document=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${WNS}"><w:body>${bodyXml}${sect}</w:body></w:document>`;
  const ct=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
  const rels=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
  const zip=new JSZip();
  zip.file("[Content_Types].xml",ct);
  zip.folder("_rels").file(".rels",rels);
  zip.folder("word").file("document.xml",document);
  return zip.generateAsync({type:"uint8array"});
}
function regHeader(title,company,uen,ref){
  return para("ASSEMBLY WORKS",{bold:true,size:11,color:NAVY,after:20})
    +para(title,{bold:true,size:15,color:NAVY,after:60})
    +para(`Company: ${company||"—"}    |    UEN: ${uen||"(pending incorporation)"}    |    Pack Ref: ${ref}`,{size:9,color:"555555",after:40})
    +para("This register is maintained by the company pursuant to the Companies Act 1967. Particulars must be updated within the statutory timeframe of any change.",{italic:true,size:8,color:GREY,after:160});
}
function regFooter(ref,sfx,note){
  return (note?para(note,{italic:true,size:8,color:GREY,after:60}):"")
    +para(`Ref: ${ref}-${sfx}   |   Maintained by Assembly Works on behalf of the company.`,{italic:true,size:8,color:GREY});
}
function buildRORC(d,ref){
  const c=d.company,rows=(d.controllers||[]).map((x,i)=>{
    const corp=(x.type||"Individual").toLowerCase().startsWith("corp");
    return [i+1,x.name||"",corp?"Corporate":"Individual",x.aliases||"—",x.address||"",x.nationality||"—",x.id_no||"",corp?"—":(x.dob||"—"),x.date_became||c.reg_date_fmt||"—",x.date_ceased||"—"];
  });
  if(!rows.length)rows.push([1,"—","—","—","—","—","—","—","—","—"]);
  const H=["No.","Full name","Type","Aliases","Residential / Registered office address","Nationality / Jurisdiction","ID / UEN no.","Date of birth","Date became controller","Date ceased"];
  const W=[520,2200,1300,1500,3100,1700,1700,1300,1700,1200];
  const body=regHeader("REGISTER OF REGISTRABLE CONTROLLERS",c.name,c.uen,ref)+table(H,rows,W)
    +para("",{after:80})+regFooter(ref,"RORC","A registrable controller is an individual or legal entity that holds, directly or indirectly, more than 25% of the shares or voting rights in the company, or otherwise exercises significant control over the company.");
  return buildDocx(body,true);
}
function buildROND(d,ref){
  const c=d.company,nd=d.nominee_director||{};
  const H=["No.","Nominee director name","ID / passport no.","Nominator name","Nominator address","Nominator nationality / jurisdiction","Date became nominee","Date ceased"];
  const W=[520,2600,1900,2300,3100,1900,1700,1200];
  const rows=[[1,nd.name||"",nd.id_no||"",nd.nominator||"—",nd.nominator_address||"—",nd.nominator_nationality||"—",nd.date_became||c.reg_date_fmt||"—",nd.date_ceased||"—"]];
  const body=regHeader("REGISTER OF NOMINEE DIRECTORS",c.name,c.uen,ref)+table(H,rows,W)
    +para("",{after:80})+regFooter(ref,"ROND","A nominee director is a director accustomed or under an obligation to act in accordance with the directions, instructions or wishes of another person. This register records the nominee director and the particulars of the nominator.");
  return buildDocx(body,true);
}
function buildRONS(d,ref){
  const c=d.company,ns=d.nominee_shareholder||{};
  const H=["No.","Nominee shareholder name","ID / UEN no.","No. of shares held","Class","Nominator name","Nominator address","Date became nominee","Date ceased"];
  const W=[520,2500,1700,1500,1100,2300,3100,1700,1200];
  const rows=[[1,ns.name||"",ns.id_no||"",ns.shares||"—",ns.class||"ORDINARY",ns.nominator||"—",ns.nominator_address||"—",ns.date_became||c.reg_date_fmt||"—",ns.date_ceased||"—"]];
  const body=regHeader("REGISTER OF NOMINEE SHAREHOLDERS",c.name,c.uen,ref)+table(H,rows,W)
    +para("",{after:80})+regFooter(ref,"RONS","A nominee shareholder holds shares in the company on behalf of another person (the nominator). This register records the nominee shareholder and the particulars of the nominator.");
  return buildDocx(body,true);
}
function buildCover(d,ref,manifest){
  const c=d.company;
  let body=para("ASSEMBLY WORKS",{bold:true,size:12,color:NAVY,after:20})
    +para("INCORPORATION DOCUMENT PACK",{bold:true,size:18,color:NAVY,after:120})
    +para(c.name,{bold:true,size:13,after:60})
    +para(`Pack Reference:  ${ref}`,{bold:true,size:11,after:40})
    +para(`Registered office:  ${c.registered_office||""}`,{size:10,after:20})
    +para(`Incorporation date:  ${c.reg_date_fmt||"(to be assigned by ACRA)"}`,{size:10,after:20})
    +para(`First financial year end:  ${c.fye_first||"(pending incorporation date)"}`,{size:10,after:20})
    +para(`Company secretary:  ${d.secretary.name}`,{size:10,after:160})
    +para("Documents in this pack",{bold:true,size:11,after:60});
  const rows=manifest.map(m=>[m.ref,m.name,m.note||""]);
  body+=table(["Ref","Document","Notes"],rows,[2600,7200,2400]);
  body+=para("",{after:120})+para("Every document in this pack carries the pack reference above. This cover sheet is generated automatically; the reference is assigned by a running counter and is never typed manually.",{italic:true,size:9,color:GREY});
  return buildDocx(body,false);
}

/* ---------- reference counter (auto-running, per browser) ---------- */
function nextRef(year){
  let c=parseInt(localStorage.getItem("aw_incorp_counter")||"0",10)+1;
  localStorage.setItem("aw_incorp_counter",String(c));
  return {ref:`AW-${year}-${String(c).padStart(4,"0")}`,n:c};
}

/* ---------- orchestrate ---------- */
async function generatePack(){
  const btn=document.getElementById("genbtn");
  const status=document.getElementById("genstatus");
  let d;
  try{ d=window.collect(); }catch(e){ alert("Could not read the form: "+e.message); return; }
  if(!d.company.name){alert("Company name is required.");return;}
  if(!d.directors.length){alert("Add at least one director.");return;}
  if(!d.shareholders.length){alert("Add at least one shareholder.");return;}

  btn.disabled=true; const old=btn.textContent; btn.textContent="Generating…";
  try{
    const T=window.TEMPLATES;
    const year=(d.company.reg_date&&/^\d{4}/.test(d.company.reg_date))?d.company.reg_date.slice(0,4):String(new Date().getFullYear());
    const {ref}=nextRef(year);
    d.company.reg_date_fmt=fmtIso(d.company.reg_date);

    const nd=d.nominee_director||{};
    const nomineeReq=!!(nd.name||nd.required);
    const dirNames=d.directors.map(x=>x.name).filter(Boolean);
    const shs=d.shareholders;
    const sumShares=shs.reduce((a,s)=>a+(parseInt(s.shares)||0),0);
    const totalShares=(d.company.total_shares!=null&&d.company.total_shares!=="")?d.company.total_shares:(sumShares||"");
    const mf={
      Company_Name:d.company.name, Company_UEN:d.company.uen||"",
      Director_Name:dirNames.join(" / "), Secretary_Name:d.secretary.name,
      Shareholder_Name:(shs[0]||{}).name||"",
      Paid_Up_Capital_Currency:d.company.paid_up_currency||"SGD",
      Paid_Up_Capital_Amt:String(d.company.paid_up_amount||""),
      Ordinary_Shares_Alloted:String(totalShares),
      Preference_Shares_Alloted:d.company.preference_shares||"Nil",
      Registered_Address:d.company.registered_office||"",
      SSIC_Code:d.company.ssic_primary||"", Business_Activities:d.company.ssic_primary_desc||"",
      FYE_first:d.company.fye_first||"", FYE_day_and_month:d.company.fye_ddmmm||"",
      Nominee_Director_Name:nomineeReq?(nd.name||""):"",
      Nominee_Director_NRIC:nomineeReq?(nd.id_no||""):"",
      Nominee_Director_Address:nomineeReq?(nd.address||""):""
    };

    const out=new JSZip();
    const safe=sani(d.company.name);
    const manifest=[];
    const add=(name,blob)=>out.file(name,blob);

    for(const spec of PACK){
      if(spec.nomineeOnly&&!nomineeReq)continue;
      const b64=T[spec.file]; if(!b64)continue;
      if(spec.perDirector&&dirNames.length>1){
        for(let i=0;i<dirNames.length;i++){
          const sub=String.fromCharCode(97+i);
          const vals={...mf,Director_Name:dirNames[i]};
          const dreps=await form45Reps(d.directors[i],b64);
          const fn=`02${sub} - Form 45 - Consent to act as Director (${sani(dirNames[i])}) (${safe}).docx`;
          add(fn,await mergeDocx(b64,vals,dreps,`Pack Ref: ${ref}-${spec.suffix}${i+1}`));
          manifest.push({ref:`${ref}-${spec.suffix}${i+1}`,name:fn,note:"Director: "+dirNames[i]});
        }
        continue;
      }
      const vals={...mf};
      vals.Director_Name=(spec.id==="form45")?(dirNames[0]||""):join(dirNames);
      let reps=null;
      if(spec.form45b)reps=await form45bReps(vals,b64);
      else if(spec.id==="form45")reps=await form45Reps(d.directors[0],b64);
      const fn=spec.out.replace("{c}",safe);
      add(fn,await mergeDocx(b64,vals,reps,`Pack Ref: ${ref}-${spec.suffix}`));
      manifest.push({ref:`${ref}-${spec.suffix}`,name:fn,note:""});
    }

    /* share certificates */
    const scTpl=T["Share Certificate Template Data.docx"];
    for(let i=0;i<shs.length;i++){
      const sh=shs[i],idt=(sh.id_type||"NRIC").toUpperCase();
      const vals={Company_Name:d.company.name,Company_UEN:d.company.uen||"",Share_Issued_to:sh.name||"",
        Identification_type:ID_LABELS[idt]||"NRIC No.",Identification_Number:sh.id_no||"",Address:sh.address||"",
        No_of_Shares:nfmt(sh.shares),Certificate_No:String(i+1),Class:sh.class||"ORDINARY"};
      const fn=`09${String.fromCharCode(97+i)} - Share Certificate No ${i+1} (${sani(sh.name)}) (${safe}).docx`;
      add(fn,await mergeDocx(scTpl,vals,null,`Pack Ref: ${ref}-SC${i+1}`));
      manifest.push({ref:`${ref}-SC${i+1}`,name:fn,note:`${nfmt(sh.shares)} ${sh.class||"ORDINARY"} shares`});
    }

    /* registers */
    (d.controllers||[]).forEach(x=>{if(!x.date_became)x.date_became=d.company.reg_date_fmt;});
    const rorcN=`10 - Register of Registrable Controllers (${safe}).docx`;
    add(rorcN,await buildRORC(d,ref)); manifest.push({ref:`${ref}-RORC`,name:rorcN,note:`${(d.controllers||[]).length} controller(s)`});
    if(nomineeReq){const n=`11 - Register of Nominee Directors (${safe}).docx`;add(n,await buildROND(d,ref));manifest.push({ref:`${ref}-ROND`,name:n,note:""});}
    const ns=d.nominee_shareholder||{};
    if(ns.name||ns.required){const n=`12 - Register of Nominee Shareholders (${safe}).docx`;add(n,await buildRONS(d,ref));manifest.push({ref:`${ref}-RONS`,name:n,note:""});}

    /* cover sheet */
    add(`00 - Pack Cover Sheet (${safe}).docx`,await buildCover(d,ref,manifest));

    const blob=await out.generateAsync({type:"blob"});
    downloadBlob(blob,`${ref} - ${safe}.zip`);
    status.innerHTML=`<span style="color:#1f7a4d;font-weight:700">✓ Generated ${manifest.length+1} documents</span> &nbsp;Pack ${ref} downloaded as a zip.`;
  }catch(e){
    console.error(e);
    alert("Generation failed: "+e.message);
    status.textContent="Generation failed — see console.";
  }finally{
    btn.disabled=false; btn.textContent=old;
  }
}
function fmtIso(iso){
  if(!iso)return "";
  const d=new Date(iso); if(isNaN(d))return "";
  const m=["January","February","March","April","May","June","July","August","September","October","November","December"];
  return `${d.getDate()} ${m[d.getMonth()]} ${d.getFullYear()}`;
}
function downloadBlob(blob,name){
  const a=document.createElement("a"); a.href=URL.createObjectURL(blob); a.download=name;
  document.body.appendChild(a); a.click(); setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove();},1500);
}

window.generatePack=generatePack;
})();
