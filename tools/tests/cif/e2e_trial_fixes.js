const {chromium}=require('playwright');const path=require('path');const fs=require('fs');const JSZip=require('jszip');
const txt=async(buf,strike)=>{const z=await JSZip.loadAsync(buf);const x=await z.file('word/document.xml').async('string');if(strike){return x.split('</w:p>').filter(p=>p.includes('<w:strike/>')).map(p=>p.replace(/<[^>]+>/g,'').slice(0,60));}return x.replace(/<[^>]+>/g,' ').replace(/\s+/g,' ');};
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({acceptDownloads:true});const pg=await ctx.newPage();pg.on('dialog',d=>d.accept());pg.on('pageerror',e=>console.log('PAGEERROR',e.message));
 await pg.goto('file://'+path.resolve('out8.html'));
 await pg.evaluate(()=>{loadSample(); document.getElementById('ssic2').value='';document.getElementById('ssic2d').value='';document.getElementById('shares_total').value='1';document.getElementById('amt').value='1.00';const r=document.querySelectorAll('[data-kind=sh]');r[1].remove();r[0].querySelector('.s_shares').value='1';r[0].querySelector('.s_amt').value='1';up();});
 await pg.waitForTimeout(800);
 console.log('notes:',await pg.evaluate(()=>allotmentCheck().notes.join(' || ')));
 const [dl]=await Promise.all([pg.waitForEvent('download'),pg.evaluate(()=>generatePack())]);
 const zp=path.resolve('e2e','trial.zip'); await dl.saveAs(zp); const z=await JSZip.loadAsync(fs.readFileSync(zp));
 const k45=Object.keys(z.files).find(n=>n.startsWith('02')); console.log('F45 struck:',await txt(await z.file(k45).async('nodebuffer'),true));
 const k06=Object.keys(z.files).find(n=>n.startsWith('06')); console.log('06 became:',(await txt(await z.file(k06).async('nodebuffer'))).match(/became an individual controller.{0,60}/)[0]);
 const k0a=Object.keys(z.files).find(n=>n.startsWith('00A')); console.log('00A:',(await txt(await z.file(k0a).async('nodebuffer'))).match(/Amount paid.{0,30}|Company email \/ phone.{0,60}/g));
 const id=await pg.evaluate(()=>AW_REGISTER.list()[0].id);
 await pg.evaluate(()=>showPart(2)); await pg.evaluate(id=>AW_P2_OPEN(AW_REGISTER.get(id)),id); await pg.waitForTimeout(400);
 await pg.fill('#setupUen','202612345K'); await pg.fill('#setupDate','2026-12-01'); await pg.click('#setupGo'); await pg.waitForTimeout(2500);
 await pg.evaluate(()=>{document.getElementById('toFolder').checked=false;});
 const dls=[]; pg.on('download',d=>dls.push(d)); await pg.click('#genBtn'); await pg.waitForTimeout(7000);
 for(const d of dls){const n=d.suggestedFilename(); const p=path.resolve('e2e','tr_'+n.slice(0,2)); await d.saveAs(p); const buf=fs.readFileSync(p);
  if(n.startsWith('05')){const x=await txt(buf); console.log('05:',x.match(/Secondary SSIC.{0,80}/)[0]);}
  if(n.startsWith('15')){const x=await txt(buf); console.log('15:',x.match(/Date ceased.{0,160}/)[0]);}
  if(n.startsWith('11')){const x=await txt(buf); console.log('11:',x.match(/Consideration.{0,120}/)[0]);}
  if(n.startsWith('07')){const bk=await JSZip.loadAsync(buf); let sh='';for(const n of Object.keys(bk.files)){if(/worksheets\/sheet\d+\.xml$/.test(n))sh+=await bk.file(n).async('string');} console.log('07 history/ref:',(sh.match(/certificate[^<]{0,40}|Incorporation pack[^<]{0,20}/g)||[]).join(' | '));}
 }
 await b.close();
})();
