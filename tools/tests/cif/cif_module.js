
/* ═══════════════════════════════════════════════════════════════════════════
   CLIENT INFORMATION FORM → INTAKE → AW CRM RECORD (added 4 Nov 2026)

   Staff who do not use Claude start here: drop the signed Client Information
   Forms (.docx, English or Chinese) on the "Start from a Client Information
   Form" card. The forms are read in the browser — nothing is uploaded — and
   every value is shown beside the field it will fill before anything is
   filled. Filled fields are tinted green until someone edits them.

   The CRM record is built from the *reviewed intake*, never straight from the
   forms: section 10 shows the full record (ID numbers and dates of birth
   included, as Joey asked), someone with authority approves it by name, and the
   approved record is written to the client folder as
   "CRM Record (COMPANY).json" and carried in the shared company list. Nothing
   on this page writes to the AW CRM itself — the approved file is what gets
   loaded, and the step is ticked here once it is.
   ═══════════════════════════════════════════════════════════════════════════ */
(function(){
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const TICK=/[☒☑✓✔■]/, BOX=/[☐☒☑✓✔■]/;
const CJK=/[　-〿㐀-䶿一-鿿＀-￯]/g;
const hx=s=>String(s==null?"":s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
const $=id=>document.getElementById(id);
const ZH=window.CIF_LABELS_ZH||{};
const COUNTRY={"singapore":"SG","singaporean":"SG","malaysia":"MY","malaysian":"MY","china":"CN","chinese":"CN","prc":"CN","hong kong":"HK","taiwan":"TW","taiwanese":"TW","india":"IN","indian":"IN","indonesia":"ID","indonesian":"ID","japan":"JP","japanese":"JP","korea":"KR","korean":"KR","south korea":"KR","thailand":"TH","thai":"TH","vietnam":"VN","vietnamese":"VN","philippines":"PH","filipino":"PH","australia":"AU","australian":"AU","new zealand":"NZ","united kingdom":"GB","british":"GB","uk":"GB","united states":"US","american":"US","usa":"US","canada":"CA","canadian":"CA","germany":"DE","german":"DE","france":"FR","french":"FR","netherlands":"NL","dutch":"NL","switzerland":"CH","swiss":"CH","russia":"RU","russian":"RU","bvi":"VG","british virgin islands":"VG","cayman islands":"KY","mauritius":"MU","myanmar":"MM","sri lanka":"LK","bangladesh":"BD","pakistan":"PK","nepal":"NP","uae":"AE","united arab emirates":"AE","italy":"IT","italian":"IT","spain":"ES","spanish":"ES","sweden":"SE","swedish":"SE","norway":"NO","israel":"IL","brazil":"BR","brazilian":"BR","south africa":"ZA","nigeria":"NG","nigerian":"NG","cambodia":"KH","新加坡":"SG","中国":"CN","中华人民共和国":"CN","马来西亚":"MY","香港":"HK","台湾":"TW","印度":"IN","印度尼西亚":"ID","印尼":"ID","日本":"JP","韩国":"KR","泰国":"TH","越南":"VN","菲律宾":"PH","澳大利亚":"AU","澳洲":"AU","新西兰":"NZ","英国":"GB","美国":"US","加拿大":"CA","德国":"DE","法国":"FR","荷兰":"NL","瑞士":"CH","俄罗斯":"RU","英属维尔京群岛":"VG","开曼群岛":"KY","毛里求斯":"MU","缅甸":"MM","斯里兰卡":"LK","孟加拉":"BD","巴基斯坦":"PK","阿联酋":"AE","柬埔寨":"KH"};
function iso2(s){
  s=String(s||"").trim(); if(/^[A-Za-z]{2}$/.test(s))return s.toUpperCase();
  const k=s.toLowerCase().replace(/[.。]/g,"").trim();
  return COUNTRY[k]||COUNTRY[k.split(/[,(（]/)[0].trim()]||"";
}
function isoDate(s){
  s=String(s||"").trim(); let m;
  if((m=s.match(/(\d{4})-(\d{2})-(\d{2})/)))return m[0];
  if((m=s.match(/(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})/)))return `${m[3]}-${m[2].padStart(2,"0")}-${m[1].padStart(2,"0")}`;
  if((m=s.match(/(\d{1,2})\s+([A-Za-z]{3})[A-Za-z]*\.?,?\s+(\d{4})/))){const i="jan feb mar apr may jun jul aug sep oct nov dec".split(" ").indexOf(m[2].toLowerCase());if(i>=0)return `${m[3]}-${String(i+1).padStart(2,"0")}-${m[1].padStart(2,"0")}`;}
  if((m=s.match(/([A-Za-z]{3})[A-Za-z]*\.?\s+(\d{1,2}),?\s+(\d{4})/))){const i="jan feb mar apr may jun jul aug sep oct nov dec".split(" ").indexOf(m[1].toLowerCase());if(i>=0)return `${m[3]}-${String(i+1).padStart(2,"0")}-${m[2].padStart(2,"0")}`;}
  if((m=s.match(/(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/)))return `${m[1]}-${m[2].padStart(2,"0")}-${m[3].padStart(2,"0")}`;
  return "";
}
const ZH_ANSWERS={"否":"No","是":"Yes","不适用":"Not applicable","护照":"Passport","身份证":"NRIC","其他":"Other","公民":"Citizen","永久居民":"PR","男":"Male","女":"Female","采用标准章程":"Adopt the model constitution","自备章程（请附上）":"Own constitution (attach)","面对面":"Face-to-face","非面对面":"Non face-to-face","由":"To be provided by Assembly Works"};
function stripZh(s){return String(s||"").replace(CJK,"").replace(/\s+/g," ").trim();}
function parseChecks(v){
  const parts=v.split(BOX), marks=v.match(new RegExp(BOX.source,"g"))||[], out=[];
  marks.forEach((m,i)=>{ if(TICK.test(m)&&i+1<parts.length){ const raw=parts[i+1]; let en=stripZh(raw).replace(/^[\s—:\-–]+|[\s—:\-–_]+$/g,"");
    if(!en){ const zh=raw.replace(/^[\s—:\-–]+|[\s—:\-–_]+$/g,""); const head=(zh.split(/\s+/)[0]||zh); en=ZH_ANSWERS[head]||zh; }
    if(en)out.push(en); } });
  return out;
}
function englishLabel(firstPara){
  const p=String(firstPara||"").trim(); if(!p)return "";
  let lab=p.replace(CJK,"").replace(/\*/g,"").replace(/\s+/g," ").trim();
  if(!/[A-Za-z]{3,}/.test(lab)){
    const zh=p.replace(/\*/g,"").replace(/\s+/g,"");
    for(const k in ZH){ if(k.replace(/\*/g,"").replace(/\s+/g,"")===zh)return ZH[k]; }
    return p;
  }
  return lab;
}
function get(rows,prefix,def){
  const p=prefix.toLowerCase();
  for(const k in rows){ if(k.toLowerCase().startsWith(p))return rows[k]; }
  return def===undefined?"":def;
}
function getAny(rows,prefixes,def){ for(const p of prefixes){ const v=get(rows,p,null); if(v!==null&&v!==""&&!(Array.isArray(v)&&!v.length))return v; } return def===undefined?"":def; }
const txt=v=>Array.isArray(v)?v.join("; "):String(v==null?"":v).trim();

/* ---- read one .docx ---- */
async function readCif(file){
  const zip=await JSZip.loadAsync(file);
  const f=zip.file("word/document.xml"); if(!f)throw new Error("not a Word document");
  const doc=new DOMParser().parseFromString(await f.async("string"),"application/xml");
  const ptext=p=>Array.from(p.getElementsByTagName("*")).filter(n=>n.namespaceURI===W&&(n.localName==="t"||n.localName==="br"||n.localName==="cr")).map(n=>n.localName==="t"?n.textContent:"\n").join("");
  const ownParas=node=>{ const out=[]; const walk=n=>{ for(const c of n.children){ if(c.localName==="tbl")continue; if(c.localName==="p")out.push(ptext(c)); else walk(c);} }; walk(node); return out.map(s=>s.trim()).filter(Boolean); };
  const body=doc.getElementsByTagNameNS(W,"body")[0];
  const rows={}, raw={}, tables=[], title=[];
  const addRow=(labelCell,valueTexts)=>{ const lab=englishLabel(labelCell[0]); if(!lab||rows[lab]!==undefined)return; const v=valueTexts.join("\n").trim(); raw[lab]=v; rows[lab]=BOX.test(v)?parseChecks(v):v; };
  const readTbl=(tbl,labelBefore)=>{
    const grid=[]; let first=true;
    for(const tr of Array.from(tbl.children).filter(c=>c.localName==="tr")){
      const cells=Array.from(tr.children).filter(c=>c.localName==="tc");
      const paras=cells.map(ownParas);
      /* a value cell may hold its tick boxes in a nested one-row table — read those too */
      const allParas=c=>Array.from(c.getElementsByTagNameNS(W,"p")).map(ptext).map(x=>x.trim()).filter(Boolean);
      const texts=cells.map((c,i)=>(paras[i].length?paras[i]:allParas(c)).join("\n"));
      grid.push(texts);
      if(first&&labelBefore&&cells.length>=2&&texts.every(t=>BOX.test(t))){ addRow([labelBefore],texts); }
      else if(cells.length===2)addRow(paras[0],[texts[1]]);
      else if(cells.length===4){ addRow(paras[0],[texts[1]]); addRow(paras[2],[texts[3]]); }
      else if(cells.length===3&&BOX.test(texts[1]+texts[2]))addRow(paras[0],[texts[1]+"   "+texts[2]]);
      first=false;
      cells.forEach(c=>Array.from(c.getElementsByTagNameNS(W,"tbl")).forEach(t=>{ if(t.parentNode===c)readTbl(t,"");}));
    }
    tables.push(grid);
  };
  let seenTbl=false, lastPara="";
  for(const ch of Array.from(body.children)){
    if(ch.localName==="p"){ const t=ptext(ch).trim(); if(t){ if(!seenTbl)title.push(t); lastPara=t; } }
    else if(ch.localName==="tbl"){ seenTbl=true; readTbl(ch,lastPara); lastPara=""; }
  }
  const t=title.join(" "), T=t.toUpperCase();
  let form="unknown";
  if(/INDIVIDUAL/.test(T)||/个人/.test(t))form="individual";
  else if(/NEW INCORPORATION/.test(T)||/新公司/.test(t))form="new_incorporation";
  else if(/EXISTING COMPANY/.test(T)||/现有公司/.test(t))form="existing_company";
  else if(/OVERSEAS/.test(T)||/境外/.test(t))form="overseas_corporate";
  else if(/CORPORATE/.test(T)||/公司客户|企业/.test(t))form="corporate_customer";
  return {file:file.name,form,title:t,rows,raw,tables};
}

/* ---- a PDF: the text layer through pdf.js (embedded); a scanned page through OCR ---- */
window.readCifPdf=async function(file,status){
  const lib=window.pdfjsLib; if(!lib||!window.CIF_PDF)throw new Error("the PDF reader is not in this copy of the generator");
  if(!lib.GlobalWorkerOptions.workerSrc){ const src=document.getElementById("pdfjsWorkerSrc"); if(src)lib.GlobalWorkerOptions.workerSrc=URL.createObjectURL(new Blob([src.textContent],{type:"text/javascript"})); }
  const data=new Uint8Array(await file.arrayBuffer());
  const r=await window.CIF_PDF.readPdfItems(data,lib);
  let items=r.items, ocr=false;
  const scanned=[]; for(let p=1;p<=r.pages;p++){ if(items.filter(i=>i.page===p&&i.s.trim()).length<12)scanned.push(p); }
  if(scanned.length){ items=items.concat(await ocrPages(r.doc,scanned,file.name,status||(()=>{}))); ocr=true; }
  const out=window.CIF_PDF.parseItems(items); out.file=file.name; out.ocr=ocr;
  if(!Object.keys(out.rows).length)throw new Error("no form fields could be read from this PDF"+(ocr?" (scanned)":""));
  return out;
};
/* OCR for a scanned page: Tesseract.js, fetched from its CDN the first time it is needed (so it
   needs an internet connection), English + Simplified Chinese. Tick boxes do not survive OCR, so
   the review says so and the boxes are checked by hand against the scan. */
let TESS=null;
async function ocrPages(doc,pages,name,status){
  if(!window.Tesseract){
    status("scanned PDF — loading the OCR engine (needs internet)…");
    await new Promise((res,rej)=>{ const sc=document.createElement("script"); sc.src="https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js"; sc.onload=res; sc.onerror=()=>rej(new Error("this PDF is a scan and the OCR engine could not be loaded — it needs an internet connection the first time; otherwise key the form from the scan")); document.head.appendChild(sc); });
  }
  if(!TESS){ TESS=await Tesseract.createWorker("eng+chi_sim",1,{logger:m=>{ if(m.status&&m.progress!=null)status(`OCR ${m.status} ${Math.round(m.progress*100)}%`); }}); }
  const items=[];
  for(const p of pages){
    const page=await doc.getPage(p); const scale=2; const vp=page.getViewport({scale});
    const canvas=document.createElement("canvas"); canvas.width=vp.width; canvas.height=vp.height;
    await page.render({canvasContext:canvas.getContext("2d"),viewport:vp}).promise;
    status(`OCR page ${p} of ${doc.numPages}…`);
    const res=await TESS.recognize(canvas);
    ((res.data&&res.data.words)||[]).forEach(w=>{ if(!w.text||!w.text.trim())return; const b=w.bbox; items.push({s:w.text,x:b.x0/scale,y:(vp.height-b.y1)/scale-(p-1)*20000,w:(b.x1-b.x0)/scale,h:(b.y1-b.y0)/scale,page:p}); });
  }
  return items;
}
/* ---- what each form gives the intake ---- */
function splitSsic(s){ s=txt(s); const m=s.match(/^\s*(\d{5})\s*[-–:.]?\s*(.*)$/s); return m?{code:m[1],desc:m[2].trim()}:{code:"",desc:s}; }
function idTypeOf(v,fallback){ const t=(window.detectIdType?detectIdType(v):null); return t||fallback||""; }
function corporateName(n){ return /\b(PTE|LTD|LIMITED|INC|LLC|LLP|CORP|CORPORATION|GMBH|SDN|BHD|CO\.|COMPANY|HOLDINGS|PLC|S\.A\.|B\.V\.|N\.V\.|LLC)\b/i.test(n||""); }
function normName(n){ return String(n||"").toUpperCase().replace(/[^A-Z0-9一-鿿]/g,""); }
function nameTokensMatch(a,b){ const A=String(a||"").toUpperCase().replace(/[^A-Z一-鿿 ]/g," ").split(/\s+/).filter(Boolean), B=String(b||"").toUpperCase().replace(/[^A-Z一-鿿 ]/g," ").split(/\s+/).filter(Boolean); if(!A.length||!B.length)return false; if(normName(a)===normName(b))return true; const inter=A.filter(x=>B.includes(x)); return inter.length>=2||(inter.length>=1&&Math.min(A.length,B.length)===1); }

function fromCompanyForm(r){
  const rows=r.rows, out={fields:{},directors:[],shareholders:[],officers:[],extras:[],notes:[],kyc:{}};
  const name=txt(getAny(rows,["Proposed Company Name – 1st","Proposed Company Name - 1st","Company / Entity Name","Company Name"]));
  if(name)out.fields.company_name=name.toUpperCase();
  const uen=txt(get(rows,"Incorporation / UEN")); if(uen&&r.form!=="new_incorporation")out.fields.uen=uen;
  const inc=isoDate(get(rows,"Date of Incorporation")); if(inc)out.fields.reg_date=inc;
  const s1=splitSsic(get(rows,"Primary Business Activity")); if(s1.code)out.fields.ssic1=s1.code; if(s1.desc)out.fields.ssic1d=s1.desc.toUpperCase();
  const s2=splitSsic(get(rows,"Secondary Business Activity")); if(s2.code)out.fields.ssic2=s2.code; if(s2.desc)out.fields.ssic2d=s2.desc.toUpperCase();
  const reg=get(rows,"Registered Office Address",[]);
  const regOpts=Array.isArray(reg)?reg:[reg];
  const regTxt=regOpts.map(o=>String(o).replace(/^Address\s*\(state below\)\s*/i,"")).join(" ").trim();
  if(regOpts.some(o=>/we do not/i.test(o)))out.notes.push("Registered office: the client has no address of their own — AW's registered office (default) stays.");
  else if(regTxt&&!/^address$/i.test(regTxt))out.fields.reg_office=regTxt.toUpperCase();
  const em=txt(getAny(rows,["Company Contact Email","Email Address"])); if(em)out.fields.co_email=em;
  const ph=txt(getAny(rows,["Company Contact Phone","Mobile Number","Phone Number"])); if(ph)out.fields.co_phone=ph;
  const con=get(rows,"Constitution",[]); if(Array.isArray(con)&&con.length)out.fields.constitution=/own|自备/i.test(con[0])?"custom":"model";
  const cur=get(rows,"Share Capital Currency",[]); if(Array.isArray(cur)&&cur.length){ const c=cur[0].replace(/^Other\s*[:：]?\s*/i,"").replace(/_/g,"").trim().toUpperCase(); if(/^[A-Z]{3}$/.test(c))out.fields.cur=c; }
  const cap=txt(getAny(rows,["Total Issued","Current Issued"])); if(cap)out.fields.amt=cap.replace(/[^\d.,]/g,"");
  const sh=txt(get(rows,"Total Number of Shares")); if(sh)out.fields.shares_total=sh.replace(/[^\d,]/g,"");
  const cls=get(rows,"Class of Shares",[]); out.defaultClass=(Array.isArray(cls)&&cls[0])?({"普通股":"ORDINARY","优先股":"PREFERENCE"}[cls[0].trim()]||cls[0].toUpperCase().replace(/^OTHER\s*[:：]?\s*/,"").replace(/^其他\s*[:：]?\s*/,"")||"ORDINARY"):"ORDINARY";
  const fye=get(rows,"Financial Year End",[]); const fyeTxt=(Array.isArray(fye)?fye.join(" "):String(fye))+" "+stripZh(String(get(r.raw||{},"Financial Year End","")).split("\n").filter(l=>!/^\s*☐/.test(l)).join(" "));
  if(/not sure|请建议|advise/i.test(fyeTxt))out.notes.push("FYE: client asked AW to advise — the AW rule date stays.");
  else { const d=isoDate(fyeTxt); if(d)out.fields.fye_date=d; else { const m=fyeTxt.match(/(\d{1,2})\s*([A-Za-z]{3})/); if(m)out.notes.push(`FYE: client wrote "${fyeTxt.replace(/^FYE\s*\(state below\)\s*/i,"").trim()}" — key the full first year-end date in section 1.`); } }
  const local=get(rows,"At least one Singapore-resident",[]); if(Array.isArray(local)&&local.some(o=>/^no/i.test(o))){ out.fields.nd_on=true; out.notes.push("No Singapore-resident director — nominee director service switched on (section 7)."); }
  const sec=get(rows,"Company Secretary",[]); if(Array.isArray(sec)&&sec.length&&/^own|自/i.test(sec[0])){ out.fields.secretary="__manual__"; const nm=sec[0].replace(/^Own\s*[:：]?\s*/i,"").replace(/_/g,"").trim(); if(nm)out.fields.sec_name=nm.toUpperCase(); out.notes.push("Client keeps their own secretary — complete section 2."); }
  const dirs=txt(getAny(rows,["Proposed Directors","Current Directors"]));
  dirs.split(/\n/).map(s=>s.trim()).filter(Boolean).forEach(line=>{
    const f=line.split(/\s*\|\s*/).map(s=>s.trim());
    if(!f[0])return;
    out.directors.push({name:f[0].toUpperCase(),id_no:f[1]||"",id_type:idTypeOf(f[1]||"","PASSPORT"),nationality:(f[2]||"").toUpperCase(),resident:f[3]||""});
  });
  const md=txt(get(rows,"Managing Director")); if(md){ out.md_ceo=md; }
  const auth=txt(get(rows,"If Assembly Works provides a nominee")); if(auth){ const f=auth.split(/\s*[,|]\s*/); out.fields.nd_nom=(f[0]||"").toUpperCase(); if(f[1])out.fields.nd_nomid=f[1]; if(f.length>2)out.fields.nd_nomaddr=f.slice(2).join(", ").toUpperCase(); }
  for(const grid of r.tables){
    const hi=grid.findIndex(row=>row.length>=5&&/name|姓名/i.test(row[1]||"")&&/shares|股份/i.test(row[4]||""));
    if(hi<0)continue;
    grid.slice(hi+1).forEach(row=>{ if(row.length>=5&&row[1].trim()){
      const idno=row[2].trim(), nm=row[1].trim();
      const corp=corporateName(nm)||/^\d{8,10}[A-Z]$/i.test(idno)||/^T\d{2}[A-Z]{2}\d{4}[A-Z]$/i.test(idno);
      out.shareholders.push({holder_type:corp?"Corporate":"Individual",name:nm.toUpperCase(),id_no:idno,id_type:idTypeOf(idno,corp?"UEN":"PASSPORT"),nationality:row[3].trim().toUpperCase(),shares:row[4].trim().replace(/[^\d,]/g,""),pct:(row[5]||"").trim(),class:out.defaultClass}); } });
    break;
  }
  const per=txt(get(rows,"Shares per class")); if(per)out.notes.push("Shares per class / amount paid: "+per);
  const ctrl=get(rows,"Any person (other than a shareholder",[]);
  if(Array.isArray(ctrl)&&ctrl.some(o=>/^yes/i.test(o))){ const d=ctrl.find(o=>/^yes/i.test(o)).replace(/^Yes\s*[—\-–:]*\s*(name\(s\) and basis\s*[:：]?)?\s*/i,"").replace(/_/g,"").trim(); out.extras.push({label:"Controller by other means (RORC)",value:d||"see CIF section F — name and basis of control",print:true}); out.notes.push("A non-shareholding controller is declared — added to section 9 and must go into the RORC register by hand."); }
  out.kyc={ownership_layers:get(rows,"Ownership Structure Layers",[]),uhc:txt(get(rows,"Name & Country of Ultimate")),
    source_of_wealth:txt(get(rows,"Source of Wealth")),source_of_funds:txt(get(rows,"Source of Funds")),
    sanctions:get(rows,"Is the entity, its UBO",[]),high_risk_countries:get(rows,"Does the entity deal",[]),
    pep:get(rows,"Is any director, shareholder or UBO a PEP",[]),pep_details:txt(get(rows,"PEP Details")),
    onboarding_mode:get(rows,"Onboarding Mode",[]),risk_rating:get(rows,"Computed Risk Rating",[]),approval:get(rows,"Approval Status",[]),
    tax_residency:txt(get(rows,"Tax Residency")),fatca:get(rows,"FATCA Classification",[]),crs:get(rows,"CRS Classification",[])};
  return out;
}
function fromIndividualForm(r){
  const rows=r.rows;
  const full=txt(get(rows,"Full Legal Name"))||txt(get(rows,"Full Name"));
  const given=txt(getAny(rows,["First Name","Given Name"])), family=txt(getAny(rows,["Last Name","Family Name","Surname"]));
  const idno=txt(get(rows,"Identification Number")), idtypeTxt=txt(get(rows,"Identification Type"));
  let id_type=idTypeOf(idno,"");
  if(!id_type){ const t=idtypeTxt.toUpperCase(); id_type=/NRIC|身份证/.test(t)?"NRIC":/FIN/.test(t)?"FIN":/PASS|护照/.test(t)?"PASSPORT":"PASSPORT"; }
  const resTxt=txt(get(rows,"Singapore Residency Status"));
  const p={name:(full||`${given} ${family}`.trim()).toUpperCase(),given,family,id_type,id_no:idno,
    nationality:txt(getAny(rows,["Nationality (primary)","Nationality"])).toUpperCase(),
    dob:isoDate(get(rows,"Date of Birth"))||txt(get(rows,"Date of Birth")),
    address:txt(get(rows,"Residential Address")).toUpperCase(),
    email:txt(get(rows,"Email Address")),contact:txt(getAny(rows,["Mobile Number","Phone Number","Contact Number"])),
    country_of_residence:txt(get(rows,"Country of Residence")),id_expiry:isoDate(get(rows,"Identity Expiry Date")),id_country:txt(get(rows,"Country of Issue")),
    residency:resTxt, gender:txt(get(rows,"Gender")),
    roles:get(rows,"This person is",[]),
    kyc:{occupation:txt(get(rows,"Occupation")),industry:txt(get(rows,"Industry")),source_of_wealth:txt(get(rows,"Source of Wealth")),source_of_funds:txt(get(rows,"Source of Funds")),
      pep:get(rows,"Are you a Politically Exposed",[]),sanctions:get(rows,"Are you subject to any sanctions",[]),bankrupt:get(rows,"Are you an undischarged bankrupt",[]),
      convicted:getAny(rows,["Have you been convicted","Convicted of any"],[]),investigation:getAny(rows,["Are you currently under investigation","Under investigation"],[]),
      nominee:get(rows,"Acting as a nominee",[]),nominator:txt(get(rows,"Nominator")),tax_residency:txt(get(rows,"Tax Residency")),signed:txt(rows["Date"]||"")}};
  return p;
}
function fromCorporateForm(r){
  const rows=r.rows;
  const name=txt(getAny(rows,["Company Name","Company / Entity Name","Entity Name"]));
  const c={name:name.toUpperCase(),id_no:txt(getAny(rows,["Incorporation / UEN","Registration Number","Company Registration"])),
    nationality:txt(getAny(rows,["Country of Incorporation","Jurisdiction"])).toUpperCase(),
    address:txt(get(rows,"Registered Office Address")).toUpperCase(),email:txt(getAny(rows,["Email Address","Contact Email"])),contact:txt(getAny(rows,["Mobile Number","Contact Phone","Phone Number"])),
    legal_form:txt(getAny(rows,["Legal Form","Entity Type"])),officers:[],ubos:[],
    kyc:{activity:txt(get(rows,"Principal business activity")),countries:txt(get(rows,"Primary countries")),source_of_wealth:txt(get(rows,"Source of Wealth")),source_of_funds:txt(get(rows,"Source of Funds")),tax_residency:txt(get(rows,"Tax Residency")),fatca:get(rows,"FATCA Classification",[])}};
  c.id_type=idTypeOf(c.id_no,"UEN"); if(c.id_type!=="UEN")c.id_type="COMPANY";
  for(const grid of r.tables){
    let cur=null;
    grid.forEach(row=>{
      const h=(row[0]||"").trim();
      if(row.length===1&&/^(OFFICER|UBO|董事|受益)/i.test(h)){ cur={kind:/^UBO|受益/i.test(h)?"ubo":"officer"}; (cur.kind==="ubo"?c.ubos:c.officers).push(cur); return; }
      if(!cur||row.length<2)return;
      const lab=englishLabel(h).toLowerCase(), v=(row[1]||"").trim();
      if(/^full legal name/.test(lab))cur.name=v.toUpperCase();
      else if(/^role/.test(lab))cur.role=BOX.test(v)?parseChecks(v).join("; "):v;
      else if(/^nationality/.test(lab))cur.nationality=v.toUpperCase();
      else if(/^date of birth/.test(lab))cur.dob=isoDate(v)||v;
      else if(/^identification type and number/.test(lab))cur.id=v;
      else if(/^identification number/.test(lab))cur.id=v;
      else if(/^identification type/.test(lab))cur.id_type_txt=v;
      else if(/^country of residence/.test(lab))cur.residence=v;
      else if(/^residential address/.test(lab))cur.address=v.toUpperCase();
      else if(/^how this person is a ubo/.test(lab))cur.basis=parseChecks(v).join("; ");
      else if(/^direct ownership/.test(lab))cur.direct_pct=v;
      if(row.length===4){ const lab2=englishLabel(row[2]).toLowerCase(), v2=(row[3]||"").trim();
        if(/^identification number/.test(lab2))cur.id=v2; else if(/^beneficial ownership/.test(lab2))cur.beneficial_pct=v2; else if(/^phone/.test(lab2))cur.contact=v2; }
      if(row.length===4&&/^email/.test(lab))cur.email=v;
    });
  }
  c.officers=c.officers.filter(o=>o.name); c.ubos=c.ubos.filter(o=>o.name);
  return c;
}

/* ---- the plan: what will be filled, shown before it is ---- */
let PLAN=null;
function buildPlan(reads){
  const plan={files:reads.map(r=>({file:r.file,form:r.form,ocr:!!r.ocr})),fields:{},directors:[],shareholders:[],officers:[],extras:[],notes:[],people:[],corporates:[],kyc:{company:null,people:[]},unmatched:[]};
  reads.filter(r=>r.ocr).forEach(r=>plan.notes.push(`${r.file} was a scanned PDF read by OCR — check every value against the scan; tick boxes and handwriting cannot be read reliably.`));
  reads.filter(r=>r.form==="unknown").forEach(r=>plan.notes.push(`${r.file}: could not tell which form this is from its title — nothing taken from it.`));
  const company=reads.filter(r=>["new_incorporation","existing_company"].includes(r.form));
  if(company.length>1)plan.notes.push("More than one company form was given — the first one is used.");
  if(company.length){ const c=fromCompanyForm(company[0]); Object.assign(plan.fields,c.fields); plan.directors=c.directors; plan.shareholders=c.shareholders; plan.extras=c.extras; plan.notes.push(...c.notes); plan.kyc.company=c.kyc; plan.md_ceo=c.md_ceo; plan.companyForm=company[0].file; }
  reads.filter(r=>r.ocr).forEach(r=>plan.notes.push(`${r.file} was read by OCR from a scan — tick-box answers (constitution, currency, FYE, PEP and the other Yes/No questions) cannot be read that way; check every box and every value against the scan.`));
  reads.filter(r=>r.form==="unknown").forEach(r=>plan.notes.push(`${r.file}: could not tell which form this is — nothing was taken from it.`));
  reads.filter(r=>r.form==="individual").forEach(r=>{
    const p=fromIndividualForm(r); p.file=r.file; plan.people.push(p);
    let hit=false;
    plan.directors.forEach(d=>{ if(nameTokensMatch(d.name,p.name)||(d.id_no&&p.id_no&&normName(d.id_no)===normName(p.id_no))){ hit=true; Object.assign(d,{name:p.name||d.name,id_no:p.id_no||d.id_no,id_type:p.id_no?p.id_type:d.id_type,nationality:p.nationality||d.nationality,dob:p.dob||"",address:p.address||"",email:p.email||"",contact:p.contact||"",cif:p.file}); } });
    plan.shareholders.forEach(s=>{ if(s.holder_type==="Individual"&&(nameTokensMatch(s.name,p.name)||(s.id_no&&p.id_no&&normName(s.id_no)===normName(p.id_no)))){ hit=true; Object.assign(s,{name:p.name||s.name,id_no:p.id_no||s.id_no,id_type:p.id_no?p.id_type:s.id_type,nationality:p.nationality||s.nationality,dob:p.dob||"",address:p.address||"",email:p.email||"",contact:p.contact||"",cif:p.file}); } });
    if(!hit){ const roles=(p.roles||[]).join(" ").toLowerCase(); plan.unmatched.push({person:p,as:/director/.test(roles)&&/shareholder/.test(roles)?"both":/director/.test(roles)?"director":/shareholder/.test(roles)?"shareholder":(plan.companyForm?"skip":"director")}); }
  });
  reads.filter(r=>["corporate_customer","overseas_corporate"].includes(r.form)).forEach(r=>{
    const c=fromCorporateForm(r); c.file=r.file; plan.corporates.push(c);
    let hit=false;
    plan.shareholders.forEach(s=>{ if(nameTokensMatch(s.name,c.name)||(s.id_no&&c.id_no&&normName(s.id_no)===normName(c.id_no))){ hit=true; Object.assign(s,{holder_type:"Corporate",name:c.name||s.name,id_no:c.id_no||s.id_no,id_type:c.id_no?c.id_type:s.id_type,nationality:c.nationality||s.nationality,address:c.address||"",email:c.email||"",contact:c.contact||"",legal_form:c.legal_form||"",cif:c.file}); } });
    if(!hit)plan.unmatched.push({corporate:c,as:plan.companyForm?"skip":"shareholder"});
    if(c.ubos.length)plan.notes.push(`${c.name}: ${c.ubos.length} UBO(s) declared on its form — the RORC register names the individual controller behind a corporate shareholder; check CONTROLLERS after the registers are made.`);
  });
  if(plan.md_ceo){ const m=plan.md_ceo; let found=false; plan.directors.forEach(d=>{ if(nameTokensMatch(d.name,m)){ found=true; if(/ceo|chief executive/i.test(m))d.is_ceo=true; else d.is_md=true; } }); if(!found)plan.officers.push({position:/ceo|chief executive/i.test(m)?"Chief Executive Officer":"Managing Director",name:m.replace(/\s*[(\-–,].*$/,"").toUpperCase()}); }
  return plan;
}

function renderPlan(plan){
  const box=$("cifReview"); if(!box)return;
  const row=(what,val,to)=>`<tr><td>${hx(what)}</td><td>${hx(val)}</td><td class="meta">${hx(to)}</td></tr>`;
  const FIELD_NAMES={company_name:"Company name",uen:"UEN",reg_date:"Incorporation date",reg_office:"Registered office",ssic1:"Primary SSIC code",ssic1d:"Primary SSIC description",ssic2:"Secondary SSIC code",ssic2d:"Secondary SSIC description",cur:"Currency",shares_total:"Total shares",amt:"Paid-up capital",constitution:"Constitution",co_email:"Company email",co_phone:"Company phone",fye_date:"First FYE",nd_on:"Nominee director service",secretary:"Secretary",sec_name:"Secretary name",nd_nom:"Authorised person (NDA)",nd_nomid:"Authorised person ID",nd_nomaddr:"Authorised person address"};
  let h=`<div class="meta" style="margin-bottom:6px">Read ${plan.files.length} form(s): ${plan.files.map(f=>hx(f.file)+" <i>("+f.form.replace(/_/g," ")+(f.ocr?", OCR":"")+")</i> <a href=\"#\" title=\"Remove this form\" onclick=\"removeCifFile('"+hx(f.file).replace(/'/g,"\\'")+"');return false;\">×</a>").join(" · ")} — <a href="#" onclick="document.getElementById('cifFiles').click();return false;">add another form…</a> · <a href="#" onclick="clearCifFiles();return false;">start over</a></div>`;
  h+=`<table class="cifT"><thead><tr><th>What the form says</th><th>Value</th><th>Goes to</th></tr></thead><tbody>`;
  for(const k in plan.fields)h+=row(FIELD_NAMES[k]||k,plan.fields[k]===true?"Yes":plan.fields[k],"Section 1–7 · "+k);
  plan.directors.forEach((d,i)=>h+=row(`Director ${i+1}`,[d.name,d.id_type+" "+d.id_no,d.nationality,d.dob,d.address,d.email,d.contact].filter(Boolean).join(" · ")+(d.is_md?" · MD":"")+(d.is_ceo?" · CEO":""),"Section 3"+(d.cif?" · particulars from "+d.cif:" · no Individual CIF matched — ID/DOB/address still to key")));
  plan.officers.forEach(o=>h+=row(o.position,o.name,"Section 4"));
  if(plan.shareholders.length&&plan.fields.amt&&plan.fields.shares_total)plan.notes.unshift("Paid-up amount per shareholder is split pro rata from the company totals — change it in section 5 if the client paid differently.");
  plan.shareholders.forEach((s,i)=>h+=row(`Shareholder ${i+1} (${s.holder_type})`,[s.name,s.id_type+" "+s.id_no,s.nationality,s.shares+" "+s.class,s.pct,s.dob,s.address].filter(Boolean).join(" · "),"Section 5"+(s.cif?" · particulars from "+s.cif:(s.holder_type==="Individual"?" · no Individual CIF matched":" · no Corporate CIF matched"))));
  plan.extras.forEach(x=>h+=row(x.label,x.value,"Section 9 · printed in document 00"));
  h+=`</tbody></table>`;
  if(plan.unmatched.length){
    h+=`<div style="margin-top:10px"><b>Forms that match nobody on the company form</b> — say where each goes:</div>`;
    plan.unmatched.forEach((u,i)=>{ const p=u.person||u.corporate; const opts=u.person?["skip","director","shareholder","both"]:["skip","shareholder"];
      h+=`<div class="meta" style="margin:4px 0">${hx(p.name)} <i>(${hx(p.file)})</i> → <select data-unmatched="${i}">${opts.map(o=>`<option value="${o}" ${o===u.as?"selected":""}>${{skip:"leave out",director:"add as director",shareholder:"add as shareholder",both:"add as director and shareholder"}[o]}</option>`).join("")}</select></div>`; });
  }
  if(plan.notes.length)h+=`<div style="margin-top:10px"><b>Check</b><ul style="margin:4px 0 0 18px">${plan.notes.map(n=>`<li>${hx(n)}</li>`).join("")}</ul></div>`;
  const kycBits=[]; if(plan.kyc.company){const k=plan.kyc.company; ["pep","sanctions","high_risk_countries","risk_rating","onboarding_mode"].forEach(x=>{const v=txt(k[x]); if(v)kycBits.push(x.replace(/_/g," ")+": "+v);});}
  plan.people.forEach(p=>{const k=p.kyc||{}; ["pep","sanctions","bankrupt","convicted","investigation","nominee"].forEach(x=>{const v=txt(k[x]); if(v&&!/^no\b/i.test(v))kycBits.push(p.name+" — "+x+": "+v);});});
  if(kycBits.length)h+=`<div style="margin-top:10px"><b>KYC declarations to note</b> (not printed anywhere; carried to the CRM record as notes)<ul style="margin:4px 0 0 18px">${kycBits.map(n=>`<li>${hx(n)}</li>`).join("")}</ul></div>`;
  h+=`<div style="margin-top:12px"><button class="btn" onclick="applyCifPlan()">Fill the intake with these</button> <span class="meta">Fills the empty form below; anything already keyed is kept unless the form has a value for it. Filled boxes are tinted green until edited.</span></div>`;
  box.innerHTML=h; box.style.display="block";
}

window.__cifEnglishLabel=englishLabel; window.__cifParseChecks=parseChecks;
/* Forms are added one at a time or several at once; each selection is ADDED to the ones
   already read (the picker allows multi-select, but most people add the company form first and
   the individual forms afterwards). A form of the same name replaces the earlier read. */
window.readCifFiles=async function(input){
  const files=Array.from(input.files||[]); if(!files.length)return;
  await addCifFiles(files); input.value="";
};
async function addCifFiles(files){
  const st=$("cifStatus"); st.textContent="Reading…";
  const kept=(window.__cifReads||[]).filter(r=>!files.some(f=>f.name===r.file));
  const reads=[], bad=[];
  for(const f of files){ try{
      if(!/\.(docx|pdf)$/i.test(f.name)){ bad.push(f.name+": only Word (.docx) or PDF forms can be read"); continue; }
      if(/\.pdf$/i.test(f.name)){ if(!window.readCifPdf)throw new Error("PDF reading is not available in this copy"); reads.push(await readCifPdf(f,m=>{st.textContent=f.name+": "+m;})); }
      else reads.push(await readCif(f));
    }catch(e){ bad.push(f.name+": "+(e.message||e)); } }
  const all=kept.concat(reads);
  if(!all.length){ st.textContent="Could not read: "+bad.join("; "); return; }
  window.__cifReads=all; PLAN=buildPlan(all);
  st.textContent=bad.length?("Skipped "+bad.join("; ")):"";
  renderPlan(PLAN);
}
window.removeCifFile=function(name){
  const all=(window.__cifReads||[]).filter(r=>r.file!==name);
  window.__cifReads=all;
  if(!all.length){ PLAN=null; $("cifReview").style.display="none"; $("cifReview").innerHTML=""; $("cifStatus").textContent=""; return; }
  PLAN=buildPlan(all); renderPlan(PLAN);
};
window.clearCifFiles=function(){ window.__cifReads=[]; PLAN=null; $("cifReview").style.display="none"; $("cifReview").innerHTML=""; $("cifStatus").textContent=""; };
/* drag-and-drop onto the card */
document.addEventListener("DOMContentLoaded",function(){
  const card=$("cifCard"); if(!card)return;
  card.addEventListener("dragover",e=>{ e.preventDefault(); card.classList.add("drop"); });
  card.addEventListener("dragleave",()=>card.classList.remove("drop"));
  card.addEventListener("drop",e=>{ e.preventDefault(); card.classList.remove("drop"); const fs=Array.from(e.dataTransfer.files||[]); if(fs.length)addCifFiles(fs); });
});

/* fill the live form from the plan, tag what was filled, remember it on the company */
window.applyCifPlan=function(){
  const plan=PLAN; if(!plan)return;
  document.querySelectorAll("#cifReview select[data-unmatched]").forEach(s=>{ plan.unmatched[Number(s.dataset.unmatched)].as=s.value; });
  const dirs=plan.directors.slice(), shs=plan.shareholders.slice();
  plan.unmatched.forEach(u=>{ if(u.person){ const p=u.person; const row={name:p.name,id_type:p.id_type,id_no:p.id_no,nationality:p.nationality,dob:p.dob,address:p.address,email:p.email,contact:p.contact,cif:p.file}; if(u.as==="director"||u.as==="both")dirs.push(Object.assign({},row)); if(u.as==="shareholder"||u.as==="both")shs.push(Object.assign({holder_type:"Individual",shares:"",class:plan.defaultClass||"ORDINARY"},row)); }
    else if(u.corporate&&u.as==="shareholder"){ const c=u.corporate; shs.push({holder_type:"Corporate",name:c.name,id_type:c.id_type,id_no:c.id_no,nationality:c.nationality,address:c.address,email:c.email,contact:c.contact,legal_form:c.legal_form,shares:"",class:plan.defaultClass||"ORDINARY",cif:c.file}); } });
  /* paid-up per holding: pro rata from the company totals when the form gives no split */
  const totalAmt=parseFloat(String(plan.fields.amt||"").replace(/[,\s]/g,"")), totalSh=parseFloat(String(plan.fields.shares_total||"").replace(/[,\s]/g,""));
  if(isFinite(totalAmt)&&isFinite(totalSh)&&totalSh>0){ shs.forEach(s=>{ const n=parseFloat(String(s.shares||"").replace(/[,\s]/g,"")); if(isFinite(n)&&!s.amount)s.amount=(totalAmt*n/totalSh).toFixed(2); }); }
  const tagged=[], rowcells=[];
  const tag=(e,where)=>{ if(!e)return; e.classList.add("from-cif"); e.title="From the client's signed CIF — check against the form; edit if needed"; if(where)rowcells.push(where); };
  const setField=(id,v)=>{ const e=$(id); if(!e)return; if(e.type==="checkbox"){ e.checked=!!v; } else { if(v===""||v==null)return; e.value=v; } tag(e); tagged.push(id); };
  /* company fields */
  for(const k in plan.fields)setField(k,plan.fields[k]);
  if(plan.fields.nd_on&&window.toggleND)toggleND();
  if(plan.fields.secretary&&window.toggleSec)toggleSec();
  /* rows: replace only when the section is empty or holds the untouched default */
  const fillRows=(wrapId,kind,list,addFn,map)=>{
    const wrap=$(wrapId); if(!wrap||!list.length)return;
    const existing=[...wrap.querySelectorAll("[data-kind="+kind+"]")];
    const empty=existing.every(r=>![...r.querySelectorAll("input[type=text],input:not([type]),input[type=date]")].some(i=>i.value.trim()));
    if(empty)existing.forEach(r=>r.remove());
    list.forEach(item=>{ const o=Object.assign({},item); delete o.cif; delete o.pct; delete o.resident; window[addFn](o); const r=wrap.lastElementChild; const idx=[...wrap.querySelectorAll("[data-kind="+kind+"]")].length-1;
      for(const f in map){ const e=r.querySelector(map[f]); if(!e)continue; if(e.type==="checkbox"?e.checked:(e.value||"").trim()){ tag(e,[kind,idx,map[f]]); } } });
  };
  fillRows("directors","dir",dirs,"addDirector",{name:".d_name",id_type:".d_idtype",id_no:".d_idno",nationality:".d_nat",dob:".d_dob",address:".d_addr",email:".d_email",contact:".d_contact",is_md:".d_md",is_ceo:".d_ceo"});
  fillRows("officers","off",plan.officers,"addOfficer",{position:".o_pos",name:".o_name"});
  fillRows("shareholders","sh",shs,"addShareholder",{holder_type:".s_type",name:".s_name",id_type:".s_idtype",id_no:".s_idno",nationality:".s_nat",dob:".s_dob",shares:".s_shares",class_sel:".s_classsel",amount:".s_amt",address:".s_addr",email:".s_email",contact:".s_contact",legal_form:".s_legalform"});
  fillRows("extras","extra",plan.extras,"addExtra",{label:".x_label",value:".x_value"});
  if(window.up)up();
  /* remember on the company: which forms, which fields, the KYC answers */
  const src={cif:{read:new Date().toISOString(),files:plan.files,fields:tagged,rowcells:rowcells,kyc:plan.kyc,people:plan.people.map(p=>({name:p.name,file:p.file,given:p.given,family:p.family,id_type:p.id_type,id_no:p.id_no,id_expiry:p.id_expiry,id_country:p.id_country,residency:p.residency,country_of_residence:p.country_of_residence,kyc:p.kyc})),corporates:plan.corporates.map(c=>({name:c.name,file:c.file,officers:c.officers,ubos:c.ubos,kyc:c.kyc}))}};
  if(window.AW_REGISTER&&AW_REGISTER.meta)AW_REGISTER.meta({cif:src.cif});
  $("cifReview").innerHTML=`<div style="color:#1f7a4d;font-weight:600">✓ Intake filled from ${plan.files.length} form(s). Check every tinted box against the signed form, then build the CRM record in section 10.</div>`;
  window.scrollTo({top:$("company_name").getBoundingClientRect().top+window.scrollY-80,behavior:"smooth"});
};
/* re-tint on reopen */
window.markCifFields=function(rec){
  document.querySelectorAll(".from-cif").forEach(e=>{e.classList.remove("from-cif");e.removeAttribute("title");});
  const c=rec&&rec.cif; if(!c)return;
  const ROWSEL={dir:"[data-kind=dir]",off:"[data-kind=off]",sh:"[data-kind=sh]",extra:"[data-kind=extra]",ctrl:"[data-kind=ctrl]"};
  const tag=e=>{ if(!e)return; e.classList.add("from-cif"); e.title="From the client's signed CIF — check against the form; edit if needed"; };
  (c.fields||[]).forEach(id=>tag($(id)));
  (c.rowcells||[]).forEach(([kind,idx,sel])=>{ const rows=document.querySelectorAll(ROWSEL[kind]||"x"); const r=rows[idx]; if(r){ const e=r.querySelector(sel); if(e&&(e.type==="checkbox"?e.checked:(e.value||"").trim()))tag(e); } });
};
document.addEventListener("input",ev=>{const t=ev.target; if(t&&t.classList&&t.classList.contains("from-cif")){t.classList.remove("from-cif");t.removeAttribute("title");}},true);
document.addEventListener("change",ev=>{const t=ev.target; if(t&&t.classList&&t.classList.contains("from-cif")){t.classList.remove("from-cif");t.removeAttribute("title");}},true);

/* ═══════════ the CRM record — drafted here, approved here, loaded elsewhere ═══════════ */
function idTypeCrm(t){ t=String(t||"").toUpperCase(); return t==="NRIC"?"nric":t==="FIN"?"fin":t==="PASSPORT"?"passport":"other"; }
function nameSplit(name,known){
  if(known&&(known.given||known.family))return {givenName:known.given||"",familyName:known.family||"",how:"from CIF"};
  const n=String(name||"").trim(); if(!n)return {givenName:"",familyName:"",how:""};
  if(n.includes(",")){ const [a,b]=n.split(",").map(s=>s.trim()); return {givenName:b||"",familyName:a||"",how:"guessed from the comma — confirm"}; }
  const t=n.split(/\s+/);
  if(t.length===1)return {givenName:n,familyName:n,how:"single name — confirm"};
  if(t.length<=3&&/^[A-Z ]+$/.test(n))return {givenName:t.slice(1).join(" "),familyName:t[0],how:"guessed: surname first (Chinese order) — confirm"};
  return {givenName:t.slice(0,-1).join(" "),familyName:t[t.length-1],how:"guessed: surname last — confirm"};
}
function splitAddress(a){ a=String(a||"").replace(/\s+/g," ").trim(); const m=a.match(/(?:SINGAPORE|S)\s*\(?(\d{6})\)?/i); const sg=!!m||/singapore|新加坡/i.test(a); return {line1:a,postalCode:m?m[1]:null,country:sg?"SG":null}; }
function residencyOf(p,known){
  const r=String((known&&known.residency)||"").toLowerCase();
  for(const [k,c] of [["citizen","citizen"],["公民","citizen"],["pr","pr"],["永久","pr"],["ep","ep"],["sp","sp"],["wp","wp"],["dp","dp"],["ltvp","ltvp"],["foreign","foreigner"]]){ if(r.startsWith(k)||r.includes(" "+k))return c; }
  const t=String(p.id_type||"").toUpperCase(); if(t==="FIN")return "unknown"; if(t==="NRIC")return "unknown";
  return p.nationality?"foreigner":"unknown";
}
function buildCrmRecord(){
  if(!window.collect)return null;
  const d=collect(); const cif=(AW_REGISTER.current&&AW_REGISTER.current()||{}).cif||null;
  const known=n=>((cif&&cif.people)||[]).find(p=>nameTokensMatch(p.name,n))||null;
  const knownCorp=n=>((cif&&cif.corporates)||[]).find(c=>nameTokensMatch(c.name,n))||null;
  const fyeD=d.company.fye_date?new Date(d.company.fye_date):null;
  const org={legalName:d.company.name,entityType:"pte_ltd",category:"company",
    lifecycleStatus:d.company.uen?"live":"pending_incorporation",relationshipStatus:"onboarding",
    uen:d.company.uen||null,incorporationDate:d.company.reg_date||null,
    fyeMonth:fyeD&&!isNaN(fyeD)?fyeD.getMonth()+1:null,fyeDay:fyeD&&!isNaN(fyeD)?fyeD.getDate():null,
    ssic:d.company.ssic_primary||null,ssicDescription:d.company.ssic_primary_desc||null,ssicSecondary:d.company.ssic_secondary||null,
    constitutionType:d.company.constitution==="custom"?"custom":"model",
    shareCapital:{currency:d.company.paid_up_currency,paidUp:d.company.paid_up_amount,totalShares:d.company.total_shares}};
  const addresses=[]; if(d.company.registered_office)addresses.push(Object.assign({party:d.company.name,kind:"registered"},splitAddress(d.company.registered_office),{providedByAw:/133 NEW BRIDGE/i.test(d.company.registered_office)}));
  const contacts=[]; if(d.company.email)contacts.push({party:d.company.name,kind:"email",value:d.company.email,isPrimary:true,purpose:"corpsec"}); if(d.company.phone)contacts.push({party:d.company.name,kind:"phone",value:d.company.phone,purpose:"corpsec"});
  const persons={}, orgs={}, rels=[], notes=[], toConfirm=[];
  const addPerson=(p,role,aw)=>{ if(!p||!p.name)return; const key=normName(p.id_no||p.name); const k=known(p.name); if(!persons[key]){ const ns=nameSplit(p.name,k);
      persons[key]={fullNameOfficial:p.name,givenName:ns.givenName,familyName:ns.familyName,nationality:iso2(p.nationality)||null,nationalityText:p.nationality||null,residencyStatus:residencyOf(p,k),
        idType:idTypeCrm(p.id_type),idNumber:p.id_no||null,dateOfBirth:p.dob||null,idExpiry:(k&&k.id_expiry)||null,passportCountry:idTypeCrm(p.id_type)==="passport"?(iso2((k&&k.id_country)||"")||iso2(p.nationality)||null):null,
        pepFlag:!!(k&&k.kyc&&txt(k.kyc.pep)&&/^yes/i.test(txt(k.kyc.pep))),email:p.email||null,phone:p.contact||null,
        addresses:p.address?[Object.assign({kind:"residential"},splitAddress(p.address))]:[],roles:[],cif:(k&&k.file)||null};
      if(aw)persons[key].awStaff=true;
      if(!aw){
        if(ns.how&&/confirm/.test(ns.how))toConfirm.push(`${p.name}: given / family name ${ns.how}`);
        if(!persons[key].nationality&&p.nationality)toConfirm.push(`${p.name}: nationality "${p.nationality}" is not a country code the CRM knows — pick it in the CRM`);
        if(!p.id_no)toConfirm.push(`${p.name}: no ID number`); if(!p.dob)toConfirm.push(`${p.name}: no date of birth`);
        if(persons[key].residencyStatus==="unknown"&&String(p.id_type||"").toUpperCase()==="NRIC")toConfirm.push(`${p.name}: NRIC holder — citizen or PR? The form does not say; pick it in the CRM`);
        if(persons[key].residencyStatus==="unknown"&&String(p.id_type||"").toUpperCase()==="FIN")toConfirm.push(`${p.name}: FIN holder — which pass (EP/SP/WP/DP/LTVP)? Pick it in the CRM`);
      }
      if(k&&k.kyc){ const kk=k.kyc; ["pep","sanctions","bankrupt","convicted","investigation","nominee"].forEach(x=>{ const v=txt(kk[x]); if(v&&!/^no\b/i.test(v))notes.push(`${p.name} — CIF ${x}: ${v}`); }); if(kk.source_of_wealth)notes.push(`${p.name} — source of wealth: ${kk.source_of_wealth}`); if(kk.source_of_funds)notes.push(`${p.name} — source of funds: ${kk.source_of_funds}`); if(kk.occupation)notes.push(`${p.name} — occupation: ${kk.occupation}${kk.industry?" ("+kk.industry+")":""}`); }
    } if(role&&!persons[key].roles.includes(role))persons[key].roles.push(role); return key; };
  const addOrg=(s)=>{ const key=normName(s.id_no||s.name); const k=knownCorp(s.name); if(!orgs[key]){ orgs[key]={legalName:s.name,entityType:/singapore/i.test(s.nationality||"")?"pte_ltd":"foreign_company",category:/singapore/i.test(s.nationality||"")?"company":"foreign_entity",uen:/singapore/i.test(s.nationality||"")?(s.id_no||null):null,registrationNumber:s.id_no||null,countryOfIncorporation:iso2(s.nationality)||null,countryText:s.nationality||null,legalForm:s.legal_form||null,email:s.email||null,phone:s.contact||null,addresses:s.address?[Object.assign({kind:"registered"},splitAddress(s.address))]:[],cif:(k&&k.file)||null,officers:(k&&k.officers)||[],ubos:(k&&k.ubos)||[]}; if(!s.id_no)toConfirm.push(`${s.name}: no registration number / UEN`); } return key; };
  (d.directors||[]).forEach(dr=>{ const key=addPerson(dr,"director"); rels.push({type:"director_of",person:dr.name,personKey:key,organisation:d.company.name,attributes:{role:dr.is_md?"managing_director":dr.is_ceo?"ceo_director":"director",nominee:false,nominee_provided_by_aw:false},validFrom:d.company.reg_date||null,source:"client",confidence:"unverified"}); });
  (d.officers||[]).forEach(o=>{ if(!o.name)return; const key=addPerson(o,"officer"); rels.push({type:"officer_of",person:o.name,personKey:key,organisation:d.company.name,attributes:{role:o.position||"officer"},source:"client",confidence:"unverified"}); });
  const total=parseFloat(String(d.company.total_shares||"").replace(/[,\s]/g,""))||0;
  (d.shareholders||[]).forEach(s=>{ const corp=String(s.holder_type||"").toLowerCase().startsWith("corp"); const key=corp?addOrg(s):addPerson(s,"shareholder"); const sh=parseFloat(String(s.shares||"").replace(/[,\s]/g,""))||0;
    rels.push({type:"shareholder_of",[corp?"organisationHolder":"person"]:s.name,holderKey:key,holderType:corp?"organisation":"person",organisation:d.company.name,attributes:{shares:sh,share_class:s.class||"ORDINARY",currency:s.currency||d.company.paid_up_currency,paid_up:s.amount||null,nominee:false,pct:total?Math.round(sh/total*10000)/100:null},validFrom:d.company.reg_date||null,source:"client",confidence:"unverified"}); });
  (d.controllers||[]).forEach(c=>{ const corp=String(c.type||"").toLowerCase().startsWith("corp"); const key=corp?normName(c.id_no||c.name):addPerson(c,"controller"); const sh=(d.shareholders||[]).find(s=>nameTokensMatch(s.name,c.name)); const shn=sh?parseFloat(String(sh.shares||"").replace(/[,\s]/g,""))||0:0;
    rels.push({type:"controller_of",[corp?"organisationHolder":"person"]:c.name,holderKey:key,holderType:corp?"organisation":"person",organisation:d.company.name,attributes:{basis:"shareholding",pct:total&&shn?Math.round(shn/total*10000)/100:null},source:"client",confidence:"unverified"}); });
  const sec=d.secretary||{}; if(sec.name){ const key=addPerson({name:sec.name,id_type:sec.id_type,id_no:sec.id_no,nationality:sec.nationality,address:sec.address,email:sec.email,contact:sec.contact},"secretary",!sec.manual); rels.push({type:"secretary_of",person:sec.name,personKey:key,organisation:d.company.name,attributes:{provided_by_aw:!sec.manual},validFrom:d.company.reg_date||null,source:"client",confidence:"unverified"}); }
  const nd=d.nominee_director||{}; if(nd.required&&nd.name){ const key=addPerson({name:nd.name,id_type:window.detectIdType?detectIdType(nd.id_no)||"NRIC":"NRIC",id_no:nd.id_no,nationality:nd.nationality,address:nd.address},"nominee director",true); rels.push({type:"director_of",person:nd.name,personKey:key,organisation:d.company.name,attributes:{role:"director",nominee:true,nominee_provided_by_aw:true,instructed_by:nd.nominator||null},validFrom:d.company.reg_date||null,source:"client",confidence:"unverified"}); if(nd.nominator)notes.push(`Nominee director ${nd.name} takes instructions from ${nd.nominator}${nd.nominator_id?" ("+nd.nominator_id+")":""}`); }
  const ns=d.nominee_shareholder||{}; if(ns.name){ rels.filter(r=>r.type==="shareholder_of"&&nameTokensMatch(r.person||r.organisationHolder,ns.name)).forEach(r=>{ r.attributes.nominee=true; r.attributes.nominator=ns.nominator||null; }); notes.push(`Nominee shareholder ${ns.name} holds ${ns.shares||"?"} ${ns.class||"ORDINARY"} shares for ${ns.nominator||"?"}`); }
  (d.extras||[]).forEach(x=>{ if(x.label||x.value)notes.push(`${x.label||"Particular"}: ${x.value||""}`); });
  if(cif&&cif.kyc&&cif.kyc.company){ const k=cif.kyc.company; ["ownership_layers","uhc","source_of_wealth","source_of_funds","sanctions","high_risk_countries","pep","pep_details","onboarding_mode","risk_rating","approval","tax_residency","fatca","crs"].forEach(x=>{ const v=txt(k[x]); if(v)notes.push(`CIF ${x.replace(/_/g," ")}: ${v}`); }); }
  if(cif&&cif.files)notes.push("Per Client Information Form(s): "+cif.files.map(f=>f.file).join(", "));
  Object.values(orgs).forEach(o=>{ (o.ubos||[]).forEach(u=>notes.push(`${o.legalName} — UBO ${u.name}${u.basis?" ("+u.basis+")":""}${u.id?" "+u.id:""}${u.dob?" DOB "+u.dob:""}`)); (o.officers||[]).forEach(u=>notes.push(`${o.legalName} — officer ${u.name}${u.role?" ("+u.role+")":""}`)); });
  const rec={kind:"aw-crm-record",schema:1,builtFrom:"Incorporation Docs Generator — reviewed intake",organisation:org,addresses,contacts,persons:Object.values(persons),relatedOrganisations:Object.values(orgs),relationships:rels,notes,toConfirm};
  return rec;
}
function crmHash(rec){ const s=JSON.stringify(rec); let h=0; for(let i=0;i<s.length;i++){ h=(h*31+s.charCodeAt(i))|0; } return (h>>>0).toString(16); }

window.buildCrmDraft=function(){
  const rec=buildCrmRecord(); if(!rec){ return; }
  const cur=AW_REGISTER.current&&AW_REGISTER.current();
  const prev=(cur&&cur.crm)||{};
  const crm={status:"draft",built:new Date().toISOString(),hash:crmHash(rec),record:rec,loaded:prev.loaded||null,approved:null,history:(prev.history||[]).slice(-20)};
  if(prev.approved&&prev.hash===crm.hash){ crm.status="approved"; crm.approved=prev.approved; }
  AW_REGISTER.meta({crm:crm});
  renderCrm();
};
function renderCrm(){
  const box=$("crmBox"); if(!box)return;
  const cur=AW_REGISTER.current&&AW_REGISTER.current(); const crm=cur&&cur.crm;
  if(!crm||!crm.record){ box.innerHTML=`<div class="meta">No CRM record drafted yet for this company. Key or import the intake, check it, then press <b>Build the CRM record</b>.</div>`; renderProgress(); return; }
  const r=crm.record; const live=buildCrmRecord(); const stale=live&&crmHash(live)!==crm.hash;
  const td=(a,b)=>`<tr><th>${hx(a)}</th><td>${hx(b==null||b===""?"—":(typeof b==="object"?JSON.stringify(b):b))}</td></tr>`;
  let h="";
  if(crm.status==="approved"&&!stale)h+=`<div class="banner ok" style="margin:0 0 10px">✓ Approved by <b>${hx(crm.approved.by)}</b> on ${hx(crm.approved.at.slice(0,10))}${crm.loaded?` · loaded into the AW CRM by ${hx(crm.loaded.by)} on ${hx(crm.loaded.at.slice(0,10))}${crm.loaded.ref?" ("+hx(crm.loaded.ref)+")":""}`:" · <b>not yet loaded into the AW CRM</b>"}</div>`;
  else if(crm.status==="approved"&&stale)h+=`<div class="banner warn" style="margin:0 0 10px">⚠ The intake changed after ${hx(crm.approved.by)} approved it on ${hx(crm.approved.at.slice(0,10))}. Rebuild the record and approve it again.</div>`;
  else h+=`<div class="banner warn" style="margin:0 0 10px">Draft built ${hx(crm.built.replace("T"," ").slice(0,16))} — <b>not approved</b>. Nothing goes into the AW CRM until someone approves it below.${stale?" The intake has changed since this draft — rebuild before approving.":""}</div>`;
  h+=`<div class="crmgrid">`;
  h+=`<div><h4>Organisation</h4><table class="kv">${td("Legal name",r.organisation.legalName)}${td("Entity",r.organisation.entityType)}${td("Lifecycle",r.organisation.lifecycleStatus)}${td("UEN",r.organisation.uen)}${td("Incorporated",r.organisation.incorporationDate)}${td("FYE",r.organisation.fyeMonth?`day ${r.organisation.fyeDay}, month ${r.organisation.fyeMonth}`:"")}${td("SSIC",[r.organisation.ssic,r.organisation.ssicDescription].filter(Boolean).join(" "))}${td("Constitution",r.organisation.constitutionType)}${td("Share capital",`${r.organisation.shareCapital.currency} ${r.organisation.shareCapital.paidUp} · ${r.organisation.shareCapital.totalShares} shares`)}${r.addresses.map(a=>td("Address ("+a.kind+")",a.line1+(a.providedByAw?" — AW registered office":""))).join("")}${r.contacts.map(c=>td(c.kind,c.value)).join("")}</table></div>`;
  r.persons.forEach(p=>{ h+=`<div><h4>Person — ${hx(p.fullNameOfficial)} <span class="meta">${hx(p.roles.join(", "))}${p.awStaff?" · AW":""}</span></h4><table class="kv">${td("Given / family",`${p.givenName} / ${p.familyName}`)}${td("Nationality",p.nationality||p.nationalityText)}${td("Residency",p.residencyStatus)}${td("ID",`${p.idType} ${p.idNumber||"—"}`)}${td("Date of birth",p.dateOfBirth)}${p.idExpiry?td("ID expiry",p.idExpiry):""}${p.passportCountry?td("Passport country",p.passportCountry):""}${td("PEP",p.pepFlag?"YES":"no")}${td("Email",p.email)}${td("Phone",p.phone)}${p.addresses.map(a=>td("Address ("+a.kind+")",a.line1)).join("")}${p.cif?td("CIF",p.cif):""}</table></div>`; });
  r.relatedOrganisations.forEach(o=>{ h+=`<div><h4>Corporate shareholder — ${hx(o.legalName)}</h4><table class="kv">${td("Entity",o.entityType)}${td("Registration no.",o.registrationNumber)}${td("Country",o.countryOfIncorporation||o.countryText)}${td("Legal form",o.legalForm)}${td("Email",o.email)}${td("Phone",o.phone)}${o.addresses.map(a=>td("Address ("+a.kind+")",a.line1)).join("")}${o.ubos.map(u=>td("UBO",u.name+(u.basis?" — "+u.basis:""))).join("")}${o.cif?td("CIF",o.cif):""}</table></div>`; });
  h+=`</div><h4>Relationships</h4><table class="cifT"><thead><tr><th>Type</th><th>Who</th><th>Attributes</th></tr></thead><tbody>${r.relationships.map(x=>`<tr><td>${hx(x.type)}</td><td>${hx(x.person||x.organisationHolder)}</td><td class="meta">${hx(Object.entries(x.attributes).filter(([k,v])=>v!==null&&v!==false&&v!=="").map(([k,v])=>k+"="+v).join(" · "))}</td></tr>`).join("")}</tbody></table>`;
  if(r.notes.length)h+=`<h4>Notes to add to the CRM record</h4><ul style="margin:4px 0 0 18px">${r.notes.map(n=>`<li>${hx(n)}</li>`).join("")}</ul>`;
  if(r.toConfirm.length)h+=`<h4 style="color:#a35a00">To confirm before approving</h4><ul style="margin:4px 0 0 18px;color:#a35a00">${r.toConfirm.map(n=>`<li>${hx(n)}</li>`).join("")}</ul>`;
  h+=`<details style="margin-top:10px"><summary class="meta">Raw record (what the CRM load reads)</summary><pre style="font-size:11px;white-space:pre-wrap;max-height:320px;overflow:auto;background:#f6f7fa;padding:8px">${hx(JSON.stringify(r,null,2))}</pre></details>`;
  h+=`<div style="margin-top:12px;display:flex;gap:10px;flex-wrap:wrap;align-items:center">`;
  if(crm.status!=="approved"||stale){ h+=`<input id="crmApprover" placeholder="Approver's name" style="max-width:220px" value="${hx((crm.approved&&crm.approved.by)||"")}"> <button class="btn" onclick="approveCrm()" ${stale&&crm.status==="approved"?"disabled":""}>Approve this record for the AW CRM</button>`; }
  else { h+=`<button class="btn ghost" onclick="withdrawCrm()">Withdraw approval</button>`; if(!crm.loaded)h+=`<input id="crmLoader" placeholder="Loaded by (name)" style="max-width:200px"> <input id="crmLoadRef" placeholder="CRM party id / ref (optional)" style="max-width:260px"> <button class="btn" onclick="markCrmLoaded()">Mark as loaded into the AW CRM</button>`; }
  h+=`<button class="btn ghost" onclick="saveCrmFile()">Save the CRM record file…</button></div>`;
  if(crm.history&&crm.history.length)h+=`<div class="meta" style="margin-top:8px">${crm.history.slice(-5).map(x=>hx(x)).join("<br>")}</div>`;
  box.innerHTML=h; renderProgress();
}
window.renderCrm=renderCrm;
window.approveCrm=function(){
  const cur=AW_REGISTER.current&&AW_REGISTER.current(); if(!cur||!cur.crm)return;
  const by=($("crmApprover")||{}).value||""; if(!by.trim()){ alert("Type the approver's name first."); return; }
  const live=buildCrmRecord(); if(crmHash(live)!==cur.crm.hash){ alert("The intake changed since this draft was built. Rebuild the record, check it, then approve."); return; }
  if(!confirm(`Approve this CRM record for ${cur.name} as ${by.trim()}?\n\nIt will be saved to the client folder with the pack and is what gets loaded into the AW CRM.`))return;
  const crm=Object.assign({},cur.crm,{status:"approved",approved:{by:by.trim(),at:new Date().toISOString()}});
  crm.history=(crm.history||[]).concat([`${crm.approved.at.slice(0,16).replace("T"," ")} approved by ${by.trim()}`]);
  AW_REGISTER.meta({crm}); renderCrm();
};
window.withdrawCrm=function(){
  const cur=AW_REGISTER.current&&AW_REGISTER.current(); if(!cur||!cur.crm)return;
  if(!confirm("Withdraw the approval? The record stays as a draft."))return;
  const crm=Object.assign({},cur.crm,{status:"draft",approved:null}); crm.history=(crm.history||[]).concat([`${new Date().toISOString().slice(0,16).replace("T"," ")} approval withdrawn`]);
  AW_REGISTER.meta({crm}); renderCrm();
};
window.markCrmLoaded=function(){
  const cur=AW_REGISTER.current&&AW_REGISTER.current(); if(!cur||!cur.crm||cur.crm.status!=="approved")return;
  const by=($("crmLoader")||{}).value||""; if(!by.trim()){ alert("Who loaded it? Type a name."); return; }
  const ref=($("crmLoadRef")||{}).value||"";
  const crm=Object.assign({},cur.crm,{loaded:{by:by.trim(),at:new Date().toISOString(),ref:ref.trim()}}); crm.history=(crm.history||[]).concat([`${crm.loaded.at.slice(0,16).replace("T"," ")} loaded into AW CRM by ${by.trim()}${ref?" ("+ref.trim()+")":""}`]);
  AW_REGISTER.meta({crm}); renderCrm();
};
window.crmRecordFile=function(rec){
  rec=rec||(AW_REGISTER.current&&AW_REGISTER.current()); const crm=rec&&rec.crm; if(!crm||!crm.record)return null;
  const safe=String(crm.record.organisation.legalName||rec.name||"").replace(/[<>:"/\\|?*\x00-\x1f]/g,"").replace(/\s+/g," ").replace(/[. ]+$/,"").trim().toUpperCase();
  return {name:`CRM Record (${safe}).json`,text:JSON.stringify({kind:"aw-crm-record",schema:1,company_id:rec.id,company:crm.record.organisation.legalName,status:crm.status,built:crm.built,approved:crm.approved,loaded:crm.loaded,hash:crm.hash,
    note:crm.status==="approved"?"Approved for loading into the AW CRM. Load it exactly as it stands; anything to change goes back through the generator and a fresh approval.":"DRAFT — not approved. Do not load into the AW CRM.",
    record:crm.record},null,2)};
};
window.saveCrmFile=async function(){
  const f=crmRecordFile(); if(!f){ alert("Build the CRM record first."); return; }
  const blob=new Blob([f.text],{type:"application/json"});
  try{ if(window.showSaveFilePicker){ const h=await showSaveFilePicker({suggestedName:f.name,types:[{description:"JSON",accept:{"application/json":[".json"]}}]}); const w=await h.createWritable(); await w.write(blob); await w.close(); return; } }catch(e){ if(e&&e.name==="AbortError")return; }
  const a=document.createElement("a"); a.href=URL.createObjectURL(blob); a.download=f.name; document.body.appendChild(a); a.click(); setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove();},1500);
};
/* the pack writes it too */
window.crmFileForPack=function(){ const f=crmRecordFile(); return f; };

/* ═══════════ where the company is in the whole process ═══════════ */
const STEPS=[
  {k:"cif",   t:"CIF read",            d:r=>!!(r.cif&&r.cif.read),                 hint:"Signed Client Information Forms read into the intake (or keyed by hand)"},
  {k:"intake",t:"Intake checked",      d:r=>!!(r.snap&&r.name&&r.name!=="Untitled intake"&&(r.data&&(r.data.directors||[]).length)), hint:"Company, directors and shareholders keyed and checked"},
  {k:"crmok", t:"CRM record approved", d:r=>!!(r.crm&&r.crm.status==="approved"),     hint:"Section 10 — approved by name"},
  {k:"pack",  t:"Pack generated",      d:r=>["pack","incorporated"].includes(r.status), hint:"Documents 00–06 + pre-printed registers written to the client folder"},
  {k:"crmin", t:"Loaded into AW CRM",  d:r=>!!(r.crm&&r.crm.loaded),                  hint:"The approved record loaded into the AW CRM (ticked in section 10)"},
  {k:"inc",   t:"Incorporated",        d:r=>r.status==="incorporated",                hint:"UEN and date keyed in Part 2"},
  {k:"regs",  t:"Registers & certificates issued", d:r=>r.status==="incorporated",     hint:"Register book 07, registers 08–10 and share certificates written in Part 2"},
  {k:"crmuen",t:"CRM updated with UEN",d:r=>!!(r.crm&&r.crm.uenUpdated),             hint:"UEN and incorporation date written back to the AW CRM", manual:true, after:"inc"},
];
window.renderProgress=function(){
  const box=$("progress"); if(!box)return;
  const r=AW_REGISTER.current&&AW_REGISTER.current();
  if(!r){ box.style.display="none"; return; }
  box.style.display="flex";
  box.innerHTML=`<span class="pname">${hx(r.name||"Untitled")}</span>`+STEPS.map((s,i)=>{ const done=!!s.d(r); const can=s.manual&&!done&&STEPS.find(x=>x.k===s.after).d(r);
    return `<span class="step ${done?"done":""}" title="${hx(s.hint)}">${done?"✓":i+1} ${hx(s.t)}${can?` <a href="#" onclick="markStep('${s.k}');return false;">tick</a>`:""}</span>`; }).join("");
};
window.markStep=function(k){
  const r=AW_REGISTER.current&&AW_REGISTER.current(); if(!r)return;
  if(k==="crmuen"){ const by=prompt("UEN and incorporation date written to the AW CRM — by whom?"); if(!by)return; const crm=Object.assign({},r.crm||{}); crm.uenUpdated={by,at:new Date().toISOString()}; crm.history=(crm.history||[]).concat([`${crm.uenUpdated.at.slice(0,16).replace("T"," ")} UEN written to AW CRM by ${by}`]); AW_REGISTER.meta({crm}); renderProgress(); }
};
})();
