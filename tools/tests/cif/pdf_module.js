
/* ═══════════════════════════════════════════════════════════════════════════
   CLIENT INFORMATION FORM — PDF READER (6 Nov 2026)

   A signed CIF usually comes back as a PDF. A PDF exported or printed from Word
   still carries its text with positions, so the form is read by lines: a line
   that starts with one of the known CIF labels opens that field, text to the
   right of the label (or on the following lines in the value column) is its
   value, and tick boxes come through as ☐ / ☒. The shareholding table is read
   by column positions. A scanned PDF has no text layer: those pages are
   rendered and sent through OCR (Tesseract.js, fetched from the CDN when first
   needed), and every value from OCR is flagged for checking — hand-written
   ticks cannot be read reliably.
   The result has the same shape as the Word reader's, so the review table, the
   fill and the CRM record are untouched.
   ═══════════════════════════════════════════════════════════════════════════ */
(function(){
const BOX=/[☐☒☑✓✔■]/;
const CJK=/[　-〿㐀-䶿一-鿿＀-￯]/g;
const norm=s=>String(s||"").toLowerCase().replace(/\*/g,"").replace(/[：:]\s*$/,"").replace(/[\s　]+/g," ").trim();
let LAB=null;
function labels(){
  if(LAB)return LAB;
  const list=(window.CIF_PDF_LABELS||[]).map(o=>({l:o.l,n:norm(o.l),d:(o.d||[]).map(norm)}));
  LAB={list,exact:new Map(list.map(o=>[o.n,o])),desc:list.flatMap(o=>o.d).join(" | ")};
  return LAB;
}
/* exact label, or the start of a label that wraps onto the next line */
function matchLabel(text){
  const L=labels(), n=norm(text); if(!n)return null;
  const ex=L.exact.get(n); if(ex)return {exact:true,label:ex};
  if(n.length>=6){ const c=L.list.filter(o=>o.n.startsWith(n+" ")||o.n.startsWith(n)); if(c.length)return {exact:false,label:c[0]}; }
  return null;
}

/* ---- pdf.js, from the copy embedded in this file ---- */
let pdfReady=null;
function pdfLib(){
  if(pdfReady)return pdfReady;
  pdfReady=new Promise((res,rej)=>{
    try{
      const lib=window.pdfjsLib||window["pdfjs-dist/build/pdf"];
      if(!lib)throw new Error("pdf.js is not embedded in this file");
      const w=document.getElementById("pdfWorkerSrc");
      if(w&&w.textContent.length>1000)lib.GlobalWorkerOptions.workerSrc=URL.createObjectURL(new Blob([w.textContent],{type:"text/javascript"}));
      res(lib);
    }catch(e){rej(e);}
  });
  return pdfReady;
}
/* text items → lines of segments: same y (±3) is one line; items less than a
   word-gap apart join into one segment */
function linesFromItems(items){
  const its=items.filter(i=>i.str&&i.str.trim()).map(i=>({x:i.x,y:i.y,w:i.w,h:i.h||10,s:i.str}));
  its.sort((a,b)=>b.y-a.y||a.x-b.x);
  const lines=[]; let cur=null;
  for(const it of its){
    if(!cur||Math.abs(it.y-cur.y)>Math.max(3,it.h*0.5)){ cur={y:it.y,items:[it]}; lines.push(cur); }
    else cur.items.push(it);
  }
  return lines.map(l=>{
    l.items.sort((a,b)=>a.x-b.x);
    const segs=[]; let s=null;
    for(const it of l.items){
      const gap=s?it.x-(s.x+s.w):0;
      if(s&&gap<Math.max(10,it.h*1.6)&&!(BOX.test(it.s.trim()[0]||"")&&s.text.trim())){ s.text+=(gap>1?" ":"")+it.s; s.w=it.x+it.w-s.x; }
      else{ s={x:it.x,w:it.w,text:it.s}; segs.push(s); }
    }
    segs.forEach(g=>g.text=g.text.replace(/\s+/g," ").trim());
    return {y:l.y,segs:segs.filter(g=>g.text)};
  });
}
async function pageLines(page){
  const tc=await page.getTextContent();
  const items=tc.items.map(i=>({str:i.str,x:i.transform[4],y:i.transform[5],w:i.width,h:i.height}));
  const chars=items.reduce((a,i)=>a+i.str.trim().length,0);
  return {lines:linesFromItems(items),chars};
}
/* ---- OCR for a page with no text layer ---- */
let ocrReady=null;
function tesseract(){
  if(ocrReady)return ocrReady;
  ocrReady=new Promise((res,rej)=>{
    if(window.Tesseract)return res(window.Tesseract);
    const s=document.createElement("script");
    s.src="https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js";
    s.onload=()=>res(window.Tesseract); s.onerror=()=>rej(new Error("OCR library could not be fetched — is this computer online?"));
    document.head.appendChild(s);
  });
  return ocrReady;
}
async function ocrPage(page,status){
  const T=await tesseract();
  const vp=page.getViewport({scale:2});
  const canvas=document.createElement("canvas"); canvas.width=vp.width; canvas.height=vp.height;
  await page.render({canvasContext:canvas.getContext("2d"),viewport:vp}).promise;
  if(status)status("OCR — reading a scanned page (first time downloads the language files)…");
  const worker=await T.createWorker("eng+chi_sim",1,{logger:m=>{ if(status&&m.status&&m.progress!=null)status(`OCR — ${m.status} ${Math.round(m.progress*100)}%`); }});
  const r=await worker.recognize(canvas);
  await worker.terminate();
  /* words → the same item shape as pdf.js, in PDF points (scale 2, y flipped) */
  const items=[];
  (r.data.words||[]).forEach(w=>{ if(!w.text.trim())return; const b=w.bbox; items.push({str:w.text,x:b.x0/2,y:(vp.height-b.y1)/2,w:(b.x1-b.x0)/2,h:(b.y1-b.y0)/2}); });
  return linesFromItems(items);
}

/* ---- lines → the form ---- */
function formFromLines(lines,opts){
  const L=labels(); const rows={}, raw={}, tables=[], title=[];
  let cur=null, table=null, seenLabel=false;
  const finish=()=>{ if(!cur)return; const v=cur.val.join("\n").trim(); const lab=window.__cifEnglishLabel?window.__cifEnglishLabel(cur.label.l):cur.label.l; if(lab&&rows[lab]===undefined){ raw[lab]=v; rows[lab]=BOX.test(v)?window.__cifParseChecks(v):v; } cur=null; };
  const isTableHeader=segs=>segs.some(g=>/name\s*\/\s*entity|姓名/i.test(g.text))&&segs.some(g=>/shares|股份/i.test(g.text));
  const upper=t=>{const l=t.replace(/[^A-Za-z]/g,""); return l.length>=4&&l===l.toUpperCase();};
  const isFurniture=segs=>{ const t=segs.map(g=>g.text).join(" "); return /\bpage\s+\d+\s+of\s+\d+\b/i.test(t)||/^Assembly Works\s*\|/i.test(t)||/CONFIDENTIAL — FOR ASSEMBLY WORKS/i.test(t)||/第\s*\d+\s*页/.test(t); };
  for(const line of lines){
    const segs=line.segs; if(!segs.length||isFurniture(segs))continue;
    if(table){
      const f=segs[0].text;
      if(/^\d{1,2}$/.test(f)){ table.rows.push(segs); continue; }
      /* a wrapped header line (e.g. "Nationality /" + "Country") before the first row */
      if(!table.rows.length&&!segs.some(g=>matchLabel(g.text)&&matchLabel(g.text).exact)){ segs.forEach(g=>{ const h=table.header.find(x=>Math.abs(x.x-g.x)<12); if(h)h.text+=" "+g.text; else table.header.push(g); }); table.header.sort((a,b)=>a.x-b.x); continue; }
      /* table over: resolve its columns from the x positions seen */
      const xs=[...new Set(table.rows.flatMap(r=>r.map(g=>Math.round(g.x/8)*8)))].sort((a,b)=>a-b);
      const hx=table.header.map(g=>g.x);
      const cols=xs.length>=hx.length?xs:hx;
      const grid=[["", ...table.header.map(g=>g.text)]].concat(table.rows.map(r=>{ const out=new Array(Math.max(cols.length,6)).fill(""); r.forEach(g=>{ let j=0,best=1e9; cols.forEach((cx,i)=>{ const d=Math.abs(g.x-cx); if(d<best){best=d;j=i;} }); out[j]=(out[j]?out[j]+" ":"")+g.text; }); return out; }));
      tables.push(grid); table=null;
    }
    if(isTableHeader(segs)){ finish(); table={header:segs,rows:[]}; continue; }
    for(const g of segs){
      const t=g.text;
      if(BOX.test(t)){ if(cur)cur.val.push(t); continue; }
      const m=matchLabel(t);
      /* a label, exact or the first line of one that wraps: opens the field at once,
         so a value to its right on the same line lands in it */
      if(m&&(m.exact||!cur||g.x<=cur.x+8||segs.indexOf(g)===0)){ finish(); cur={label:m.label,x:g.x,val:[]}; seenLabel=true; continue; }
      if(!seenLabel){ title.push(t); continue; }
      if(cur&&g.x<=cur.x+8){ if(upper(t)&&!cur.val.length&&!/^[A-Z]\.$/.test(t))finish(); continue; }  /* label-column text: a heading closes the field; a description is dropped */
      if(!cur&&upper(t))continue;
      if(cur)cur.val.push(t);
    }
  }
  finish();
  if(table){ const grid=[["", ...table.header.map(g=>g.text)]].concat(table.rows.map(r=>r.map(g=>g.text))); tables.push(grid); }
  return {rows,raw,tables,title:title.join(" ")};
}

window.__cifFormFromItems=items=>formFromLines(linesFromItems(items));
window.readCifPdf=async function(file,status){
  const lib=await pdfLib();
  const doc=await lib.getDocument({data:new Uint8Array(await file.arrayBuffer())}).promise;
  let lines=[], ocr=false;
  for(let p=1;p<=doc.numPages;p++){
    const page=await doc.getPage(p);
    const got=await pageLines(page);
    if(got.chars<40){ if(status)status(`Page ${p} has no text layer — scanned. Trying OCR…`); lines=lines.concat(await ocrPage(page,status)); ocr=true; }
    else lines=lines.concat(got.lines);
  }
  const f=formFromLines(lines);
  const t=f.title, T=t.toUpperCase();
  let form="unknown";
  if(/INDIVIDUAL/.test(T)||/个人/.test(t))form="individual";
  else if(/NEW INCORPORATION/.test(T)||/新公司/.test(t))form="new_incorporation";
  else if(/EXISTING COMPANY/.test(T)||/现有公司/.test(t))form="existing_company";
  else if(/OVERSEAS/.test(T)||/境外/.test(t))form="overseas_corporate";
  else if(/CORPORATE/.test(T)||/公司客户|企业/.test(t))form="corporate_customer";
  return {file:file.name,form,title:t,rows:f.rows,raw:f.raw,tables:f.tables,ocr};
};
})();
