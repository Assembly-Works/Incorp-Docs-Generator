const {chromium}=require('playwright');const path=require('path');const fs=require('fs');const JSZip=require('jszip');
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({acceptDownloads:true});const pg=await ctx.newPage();const dialogs=[];pg.on('dialog',d=>{dialogs.push(d.message());d.accept();});pg.on('pageerror',e=>console.log('PAGEERROR',e.message));
 await pg.goto('file://'+path.resolve('out4.html'));
 await pg.setInputFiles('#cifFiles',['filled/zh_co.docx','filled/zh_ind.docx']);
 await pg.waitForFunction(()=>document.getElementById('cifReview').style.display==='block');
 await pg.evaluate(()=>applyCifPlan()); await pg.waitForTimeout(1000);
 // nominee authorised person
 await pg.evaluate(()=>{document.getElementById('nd_nom').value='ZHANG WEI';document.getElementById('nd_nomid').value='E12345678';document.getElementById('nd_nat').value='CHINESE';document.getElementById('nd_nomaddr').value='北京市朝阳区建国路88号';up();});
 await pg.waitForTimeout(1200);
 console.log('banner:',await pg.$eval('#ruleBanner',e=>e.textContent));
 const [dl]=await Promise.all([pg.waitForEvent('download'),pg.evaluate(()=>generatePack())]);
 const zp=path.resolve('e2e','zh.zip'); await dl.saveAs(zp); const z=await JSZip.loadAsync(fs.readFileSync(zp)); console.log('pack:',Object.keys(z.files).map(n=>n.slice(0,4)).join(' '));
 const id=await pg.evaluate(()=>AW_REGISTER.list()[0].id);
 await pg.evaluate(()=>showPart(2)); await pg.evaluate(id=>AW_P2_OPEN(AW_REGISTER.get(id)),id); await pg.waitForTimeout(400);
 await pg.fill('#setupUen','202699999A'); await pg.fill('#setupDate','2026-12-10'); await pg.click('#setupGo'); await pg.waitForTimeout(2500);
 await pg.evaluate(()=>{document.getElementById('toFolder').checked=false;});
 const dls=[]; pg.on('download',d=>dls.push(d)); await pg.click('#genBtn'); await pg.waitForTimeout(7000);
 console.log('part2:',dls.map(d=>d.suggestedFilename().slice(0,45)).join(' | '));
 let n=0; for(const d of dls){const p=path.resolve('e2e','zh_'+(n++)); await d.saveAs(p); const buf=fs.readFileSync(p); let x=''; try{const zz=await JSZip.loadAsync(buf); const f=zz.file('word/document.xml'); if(f)x=(await f.async('string')).replace(/<[^>]+>/g,' ').replace(/\s+/g,' ');}catch(e){} console.log('>>',n,x.slice(0,160));}
 for(const d of []){const p=path.resolve('e2e',d.suggestedFilename()); await d.saveAs(p); const zz=await JSZip.loadAsync(fs.readFileSync(p)); const x=(await zz.file('word/document.xml').async('string')).replace(/<[^>]+>/g,' ').replace(/\s+/g,' '); console.log('>>',d.suggestedFilename().slice(0,40),x.slice(0,900));}
 // guard: new company, director Jonathan + secretary Jonathan
 await pg.reload(); await pg.waitForTimeout(400);
 await pg.evaluate(()=>{loadSample(); document.querySelectorAll('[data-kind=dir]').forEach((r,i)=>{if(i>0)r.remove();}); document.querySelector('.d_name').value='LOO YUN HAW, JONATHAN'; document.querySelector('.d_idno').value='S8809748C'; document.getElementById('secretary').value='LOO YUN HAW, JONATHAN'; up();});
 await pg.waitForTimeout(500); console.log('guard banner:',await pg.$eval('#ruleBanner',e=>e.textContent));
 dialogs.length=0; await pg.evaluate(()=>generatePack()); await pg.waitForTimeout(800); console.log('guard alert:',dialogs.join(' || ').slice(0,200));
 await b.close();
})();
