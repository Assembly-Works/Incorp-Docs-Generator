const {chromium}=require('playwright');const path=require('path');const fs=require('fs');const JSZip=require('jszip');
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({acceptDownloads:true});const pg=await ctx.newPage();pg.on('dialog',d=>d.accept());pg.on('pageerror',e=>console.log('PAGEERROR',e.message));
 await pg.goto('file://'+path.resolve('out5.html'));
 await pg.evaluate(()=>loadSample()); await pg.waitForTimeout(800);
 const [dl]=await Promise.all([pg.waitForEvent('download'),pg.evaluate(()=>generatePack())]);
 const zp=path.resolve('e2e','el.zip'); await dl.saveAs(zp); const z=await JSZip.loadAsync(fs.readFileSync(zp));
 const k=Object.keys(z.files).find(n=>n.startsWith('01')); const inner=await JSZip.loadAsync(await z.file(k).async('nodebuffer')); const x=(await inner.file('word/document.xml').async('string')).replace(/<[^>]+>/g,' ').replace(/\s+/g,' ');
 console.log('EL schedule A:',/Schedule A/.test(x),'|',x.match(/The agreed fees.{0,140}/)[0]);
 const id=await pg.evaluate(()=>AW_REGISTER.list()[0].id);
 await pg.evaluate(()=>showPart(2)); await pg.evaluate(id=>AW_P2_OPEN(AW_REGISTER.get(id)),id); await pg.waitForTimeout(400);
 await pg.fill('#setupUen','202612345K'); await pg.fill('#setupDate','2026-12-01'); await pg.click('#setupGo'); await pg.waitForTimeout(2500);
 await pg.evaluate(()=>{document.getElementById('toFolder').checked=false;});
 const dls=[]; pg.on('download',d=>dls.push(d)); await pg.click('#genBtn'); await pg.waitForTimeout(7000);
 for(const d of dls.filter(d=>/^(15|16)/.test(d.suggestedFilename()))){const p=path.resolve('e2e',d.suggestedFilename()); await d.saveAs(p); const zz=await JSZip.loadAsync(fs.readFileSync(p)); const t=(await zz.file('word/document.xml').async('string')).replace(/<[^>]+>/g,' ').replace(/\s+/g,' '); console.log('>>',t.slice(0,700));}
 await b.close();
})();
