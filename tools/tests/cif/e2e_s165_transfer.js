const {chromium}=require('playwright');const path=require('path');const fs=require('fs');const JSZip=require('jszip');
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({acceptDownloads:true});const pg=await ctx.newPage();pg.on('dialog',d=>d.accept());pg.on('pageerror',e=>console.log('PAGEERROR',e.message));
 await pg.goto('file://'+path.resolve('out3.html'));
 await pg.evaluate(()=>loadSample()); await pg.waitForTimeout(800);
 const [dl]=await Promise.all([pg.waitForEvent('download'),pg.evaluate(()=>generatePack())]);
 const id=await pg.evaluate(()=>AW_REGISTER.list()[0].id);
 await pg.evaluate(()=>showPart(2)); await pg.evaluate(id=>AW_P2_OPEN(AW_REGISTER.get(id)),id); await pg.waitForTimeout(400);
 await pg.fill('#setupUen','202612345K'); await pg.fill('#setupDate','2026-12-01'); await pg.click('#setupGo'); await pg.waitForTimeout(2500);
 await pg.evaluate(()=>{document.getElementById('toFolder').checked=false;});
 let dls=[]; pg.on('download',d=>dls.push(d)); await pg.click('#genBtn'); await pg.waitForTimeout(6000);
 // save the book, reload it as an existing company
 const book=dls.find(d=>d.suggestedFilename().startsWith('07')); const bp=path.resolve('e2e','book.xlsx'); await book.saveAs(bp);
 await pg.reload(); await pg.waitForTimeout(500); await pg.evaluate(()=>showPart(2));
 await pg.setInputFiles('#file',bp); await pg.waitForTimeout(1500);
 console.log('holdings:',await pg.evaluate(()=>[...document.querySelectorAll('#holdings tr')].map(r=>r.innerText.replace(/\s+/g,' ').slice(0,80))));
 // transfer 1000 from cert 001 to XU BING
 await pg.evaluate(()=>{const s=document.getElementById('f_transfer_cert'); s.value=[...s.options].find(o=>/001/.test(o.textContent)).value; s.dispatchEvent(new Event('change',{bubbles:true}));});
 await pg.fill('#f_transfer_shares','1000'); await pg.fill('#f_transfer_date','2027-01-15');
 await pg.fill('#f_transfer_to_name','XU BING'); await pg.fill('#f_transfer_to_idno','S7654321B'); await pg.fill('#f_transfer_to_addr','2 Sample Road');
 await pg.waitForTimeout(500); await pg.click('#applyBtn'); await pg.waitForTimeout(500);
 console.log('moves:',await pg.$eval('#moves',e=>e.innerText.slice(0,200)));
 dls=[]; await pg.click('#genBtn'); await pg.waitForTimeout(6000);
 console.log('case run:',dls.map(d=>d.suggestedFilename()).join(' | '));
 for(const d of dls.filter(d=>/s165/.test(d.suggestedFilename()))){ const p=path.resolve('e2e',d.suggestedFilename()); await d.saveAs(p); const z=await JSZip.loadAsync(fs.readFileSync(p)); const x=(await z.file('word/document.xml').async('string')).replace(/<[^>]+>/g,' ').replace(/\s+/g,' '); console.log('---',d.suggestedFilename()); console.log(x.slice(0,750)); console.log('leftover:',(x.match(/\{[^}]*\}/g)||[]).join(',')); }
 await b.close();
})();
