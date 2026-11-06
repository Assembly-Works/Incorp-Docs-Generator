/* ─── Client Information Form from a PDF ─────────────────────────────────────
   A PDF has no table cells, only positioned text. Each page's text items are
   grouped into lines, each line split into cells where the text jumps, and the
   cells are read with the same label dictionary the Word reader uses: a cell
   that is a known label starts a row, everything else is the value. Tick boxes
   survive as the ☐ / ☒ glyphs. The result has the shape readCif() returns, so
   buildPlan() does not know which kind of file it came from.
   Works in the browser (pdf.js embedded) and in Node for the tests. */
(function(root){
const LAB=(root.CIF_LABELS_EN||{labels:[],noise:[]});
const ZH=root.CIF_LABELS_ZH||{};
const CJK=/[　-〿㐀-䶿一-鿿＀-￯]/g;
const BOX=/[☐☒☑✓✔■]/;
const norm=s=>String(s||"").replace(CJK,"").replace(/\*/g,"").replace(/\s+/g," ").trim().toLowerCase();
const LABELS=LAB.labels.map(norm).filter(Boolean);
const ZHNORM={}; Object.keys(ZH).forEach(k=>{ ZHNORM[String(k).replace(/\*/g,"").replace(/\s+/g,"")]=ZH[k]; });
function zhLabel(s){ const k=String(s||"").replace(/\*/g,"").replace(/\s+/g,""); if(ZHNORM[k])return ZHNORM[k]; for(const z in ZHNORM){ if(z.length>=4&&(k.startsWith(z)||z.startsWith(k)&&k.length>=4))return ZHNORM[z]; } return ""; }
/* a cell is a label when it is one, or the first line of one (wrapped), or a Chinese label we know */
function labelOf(cell){
  const t=String(cell||"").trim(); if(!t||BOX.test(t))return "";
  const n=norm(t);
  if(n){
    if(LABELS.includes(n))return n;
    if(n.length>=10){ const hit=LABELS.find(l=>l.startsWith(n)); if(hit)return hit; }
    if(/^[a-z]/.test(n)&&n.length>=6){ const hit=LABELS.find(l=>n.startsWith(l)&&n.length-l.length<=3); if(hit)return hit; }
  }
  if(/[一-鿿]/.test(t)){ const en=zhLabel(t); if(en)return norm(en); }
  return "";
}
function displayLabel(n){ const orig=LAB.labels.find(l=>norm(l)===n); return orig?orig.replace(/\*/g,"").replace(/\s+/g," ").trim():n; }
function parseChecks(v){
  const parts=v.split(/[☐☒☑✓✔■]/), marks=v.match(/[☐☒☑✓✔■]/g)||[], out=[];
  marks.forEach((m,i)=>{ if(/[☒☑✓✔■]/.test(m)&&i+1<parts.length){ let en=parts[i+1].replace(CJK,"").replace(/\s+/g," ").replace(/^[\s—:\-–]+|[\s—:\-–_]+$/g,""); if(!en){ const zh=parts[i+1].replace(/^[\s—:\-–]+|[\s—:\-–_]+$/g,""); en=({"否":"No","是":"Yes","不适用":"Not applicable","护照":"Passport","身份证":"NRIC","其他":"Other","公民":"Citizen","永久居民":"PR","采用标准章程":"Adopt the model constitution","自备章程（请附上）":"Own constitution (attach)","面对面":"Face-to-face","非面对面":"Non face-to-face","由":"To be provided by Assembly Works"})[(zh.split(/\s+/)[0]||zh)]||zh; } if(en)out.push(en); } });
  return out;
}

/* items: [{s,x,y,w,h,page}] with y increasing upwards (pdf.js convention) → lines → cells */
function linesOf(items){
  const it=items.filter(i=>i.s!=null&&i.s!=="").map(i=>Object.assign({},i,{sp:/^\s+$/.test(i.s)}));
  it.sort((a,b)=>(a.page-b.page)||(Math.round(b.y)-Math.round(a.y))||(a.x-b.x));
  const lines=[]; let cur=null;
  for(const i of it){
    if(cur&&cur.page===i.page&&Math.abs(cur.y-i.y)<=3.5){ cur.items.push(i); }
    else{ cur={page:i.page,y:i.y,items:[i]}; lines.push(cur); }
  }
  /* first pass: cells split at every gap > 9, to learn where the columns start */
  const split=(l,keep)=>{
    l.items.sort((a,b)=>a.x-b.x);
    const cells=[]; let c=null, prevEnd=null;
    for(const i of l.items){
      if(i.sp){ if(i.w>=9){ c=null; } else if(c){ c.text+=" "; } prevEnd=i.x+i.w; continue; }
      const gap=prevEnd==null?0:i.x-prevEnd;
      if(!c||(gap>9&&(!keep||keep(c,i,gap)))){ c={x:i.x,text:i.s,end:i.x+i.w}; cells.push(c); }
      else{ c.text+=(gap>1.5&&!/\s$/.test(c.text)?" ":"")+i.s; c.end=i.x+i.w; }
      prevEnd=i.x+i.w;
    }
    return cells.map(x=>({x:x.x,text:x.text.replace(/\s+/g," ").trim()})).filter(x=>x.text);
  };
  const starts={};
  lines.forEach(l=>split(l).forEach((c,i)=>{ if(i>0){ const k=Math.round(c.x); starts[k]=(starts[k]||0)+1; } }));
  const isColumn=x=>{ for(let d=-3;d<=3;d++){ if((starts[Math.round(x)+d]||0)>=3)return true; } return false; };
  /* second pass: a split inside justified text is undone unless the right part starts a column,
     the gap is a real column gap, or the left part is a label */
  lines.forEach(l=>{ l.cells=split(l,(c,i,gap)=>gap>16||isColumn(i.x)||!!labelOf(c.text.replace(/\s+/g," ").trim())||/[☐☒☑✓✔■]\s*$/.test(c.text)); });
  return lines.filter(l=>l.cells.length);
}

/* lines → the rows dictionary, the raw values and a grid like the Word reader's */
const PAGE_NOISE=/^(Assembly Works \| CIF|Confidential\b|Page \d+ of \d+|\d+ \/ \d+$)/i;
const NOISE=new Set((LAB.noise||[]).map(x=>norm(x)));
function isHeading(t){ const n=norm(t); if(!n)return true; if(NOISE.has(n))return true; if(/^section\b/.test(n))return true; if(/^[a-z]\. /.test(n)&&t===t.toUpperCase())return true; if(t.length<=45&&t===t.toUpperCase()&&/[A-Z]{3,}/.test(t))return true; return false; }
function assemble(lines){
  const rows={}, raw={}, grid=[]; let title=[]; let seenLabel=false;
  let cur=null;              /* {label, value, lx, vx, y} */
  const commit=()=>{ if(!cur)return; const v=cur.value.trim(); const lab=displayLabel(cur.label); if(lab&&rows[lab]===undefined){ raw[lab]=v; rows[lab]=BOX.test(v)?parseChecks(v):v; } grid.push([lab,v]); cur=null; };
  let table=null, prev=null;
  for(let li=0;li<lines.length;li++){
    const l=lines[li]; const cells=l.cells;
    const one=cells.length===1?cells[0].text:null;
    if(one!=null&&PAGE_NOISE.test(one)){ continue; }                         /* running header / footer: the row may continue over the page */
    const joined=cells.map(c=>c.text).join(" | ");
    /* the shareholder table */
    if(!table&&cells.length>=4&&/name|姓名/i.test(joined)&&/shares|股份/i.test(joined)&&!/per line|per class|每行|一人/i.test(joined)){
      commit();
      const cols=cells.map(c=>({x:c.x,h:c.text}));
      /* a header cell wrapped onto the line above or below joins the header */
      for(const nb of [prev,lines[li+1]]){ if(nb&&nb.cells.length===1&&Math.abs(nb.y-l.y)<=9&&!/^\d+$/.test(nb.cells[0].text)){ const c=nb.cells[0]; const hit=cols.find(k=>Math.abs(k.x-c.x)<=8); if(hit)hit.h+=" "+c.text; else cols.push({x:c.x,h:c.text}); if(nb===lines[li+1])li++; } }
      cols.sort((a,b)=>a.x-b.x); if(cols[0]&&/^(no\.?\s*|序号\s*|#\s*)+$/i.test(cols[0].h.trim()))cols.shift();
      table={cols,n:0}; grid.push([""].concat(cols.map(k=>k.h))); prev=l; continue;
    }
    if(table){
      const numbered=/^\d{1,2}$/.test(cells[0].text);
      if(numbered||(cells.length>=3&&!cells.some(c=>labelOf(c.text)))){
        const row=new Array(table.cols.length).fill("");
        cells.forEach(c=>{ if(numbered&&c===cells[0])return; let best=0,bd=1e9; table.cols.forEach((k,i)=>{ const d=Math.abs(c.x-k.x); if(d<bd){bd=d;best=i;} }); row[best]=(row[best]?row[best]+" ":"")+c.text; });
        /* shares and % squeezed into one cell when the % column was never a column start */
        let pi=table.cols.findIndex(k=>/%/.test(k.h)); const si=table.cols.findIndex(k=>/shares|股份/i.test(k.h));
        if(si>=0){ const m=String(row[si]||"").match(/^([\d,.]+)\s+([\d.]+\s*%)$/); if(m){ row[si]=m[1]; if(pi>si)row[pi]=m[2]; else if(pi<0&&si===row.length-1)row.push(m[2]); } }
        if(row.some(v=>v))grid.push([numbered?cells[0].text:""].concat(row));
        prev=l; continue;
      }
      table=null;
    }
    if(!seenLabel&&!cells.some(c=>labelOf(c.text))){ title.push(joined.replace(/ \| /g," ")); prev=l; continue; }
    if(one!=null&&!labelOf(one)&&isHeading(one)&&!(cur&&cur.vx!=null&&Math.abs(cells[0].x-cur.vx)<=8)){ commit(); grid.push([one]); prev=l; continue; }
    let lineHasValue=false;
    for(const c of cells){
      const lab=labelOf(c.text);
      if(lab){
        if(cur&&!cur.value&&Math.abs(c.x-cur.lx)<=8&&lab.length>cur.label.length&&lab.startsWith(cur.label)){ cur.label=lab; continue; }
        commit(); seenLabel=true; cur={label:lab,rawLabel:c.text,value:"",lx:c.x,vx:null,y:l.y}; continue;
      }
      if(cur&&Math.abs(c.x-cur.lx)<=8){            /* label column: wrapped label or its hint text */
        if(!cur.value){ cur.rawLabel+=" "+c.text; const n=norm(cur.rawLabel); const hit=LABELS.find(x=>x===n)||LABELS.find(x=>x.startsWith(n))||LABELS.find(x=>n.startsWith(x)&&n.length-x.length<=3); if(hit)cur.label=hit; }
        continue;
      }
      if(cur&&c.x>cur.lx+20){                        /* value column */
        if(cur.vx==null)cur.vx=c.x;
        cur.value+=(cur.value?(lineHasValue?" ":"\n"):"")+c.text; lineHasValue=true; continue;
      }
      if(!cur){ grid.push([c.text]); }
    }
    prev=l;
  }
  commit();
  return {rows,raw,grid,title:title.join(" ")};
}

async function readPdfItems(data,pdfjsLib){
  const doc=await pdfjsLib.getDocument({data}).promise;
  const items=[]; let textPages=0;
  for(let p=1;p<=doc.numPages;p++){
    const page=await doc.getPage(p); const tc=await page.getTextContent();
    const n=tc.items.filter(i=>i.str!==undefined&&i.str.trim()).length; if(n>=12)textPages++;
    tc.items.forEach(i=>{ if(i.str===undefined)return; items.push({s:i.str,x:i.transform[4],y:i.transform[5]-(p-1)*20000,w:i.width,h:i.height,page:p}); });
  }
  return {items,pages:doc.numPages,textPages,doc};
}

function formOf(title,rows){
  const T=String(title||"").toUpperCase(), t=String(title||"");
  if(/INDIVIDUAL/.test(T)||/个人/.test(t))return "individual";
  if(/NEW INCORPORATION/.test(T)||/新公司/.test(t))return "new_incorporation";
  if(/EXISTING COMPANY/.test(T)||/现有公司/.test(t))return "existing_company";
  if(/OVERSEAS/.test(T)||/境外/.test(t))return "overseas_corporate";
  if(/CORPORATE/.test(T)||/公司客户|企业/.test(t))return "corporate_customer";
  if(rows["Proposed Company Name – 1st choice"]!==undefined)return "new_incorporation";
  if(rows["Full Legal Name"]!==undefined&&rows["Company Name"]===undefined)return "individual";
  if(rows["Company Name"]!==undefined)return "corporate_customer";
  return "unknown";
}

root.CIF_PDF={
  parseItems:function(items){
    const lines=linesOf(items);
    const res=assemble(lines);
    return {form:formOf(res.title,res.rows),title:res.title,rows:res.rows,raw:res.raw,tables:[res.grid]};
  },
  readPdfItems:readPdfItems,
  linesOf:linesOf
};
})(typeof window!=="undefined"?window:globalThis);
