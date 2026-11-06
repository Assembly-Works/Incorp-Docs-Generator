const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const pdfjs=require('pdfjs-dist/legacy/build/pdf.js');
(async()=>{
 // word-level items, as OCR would hand them over
 const doc=await pdfjs.getDocument({data:new Uint8Array(fs.readFileSync('pdf/ind1.pdf'))}).promise;const items=[];
 for(let p=1;p<=doc.numPages;p++){const pg=await doc.getPage(p);const tc=await pg.getTextContent();for(const i of tc.items){ if(!i.str.trim())continue; const words=i.str.split(/\s+/).filter(Boolean); const cw=i.width/Math.max(i.str.length,1); let x=i.transform[4]; for(const w of words){ items.push({str:w,x:x,y:i.transform[5]-p*1000,w:cw*w.length,h:i.height}); x+=cw*(w.length+1);} }}
 const b=await chromium.launch();const pg=await b.newPage();pg.on('pageerror',e=>console.log('PAGEERROR',e.message));
 await pg.goto('file://'+path.resolve('out6.html'));
 const r=await pg.evaluate(items=>{const f=window.__cifFormFromItems(items);return Object.entries(f.rows).filter(([k,v])=>v&&String(v).length).slice(0,20);},items);
 console.log(JSON.stringify(r));
 await b.close();
})();
