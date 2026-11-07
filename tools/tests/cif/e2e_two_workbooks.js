const {chromium}=require('playwright');const path=require('path');const fs=require('fs');const JSZip=require('jszip');
const sheets=async buf=>{const z=await JSZip.loadAsync(buf);const wb=await z.file('xl/workbook.xml').async('string');return (wb.match(/name="[^"]+"/g)||[]).map(x=>x.slice(6,-1)).join(',');};
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({acceptDownloads:true});const pg=await ctx.newPage();pg.on('dialog',d=>d.accept());pg.on('pageerror',e=>console.log('PAGEERROR',e.message));
 await pg.goto('file://'+path.resolve('out9.html'));
 await pg.evaluate(()=>loadSample()); await pg.waitForTimeout(800);
 const [dl]=await Promise.all([pg.waitForEvent('download'),pg.evaluate(()=>generatePack())]);
 const zp=path.resolve('e2e','split.zip'); await dl.saveAs(zp); const z=await JSZip.loadAsync(fs.readFileSync(zp)); console.log('pack:',Object.keys(z.files).map(n=>n.slice(0,4)).join(' '));
 const k00=Object.keys(z.files).find(n=>n.startsWith('00')); const x00=(await (await JSZip.loadAsync(await z.file(k00).async('nodebuffer'))).file('word/document.xml').async('string')).replace(/<[^>]+>/g,' ').replace(/\s+/g,' '); console.log('00:',(x00.match(/Total issued share capital.{0,60}|Email address [^ ]+ Contact number [^ ]+/g)||[]).join(' | '));
 console.log('status:',await pg.$eval('#genstatus',e=>e.innerText.slice(0,400)));
 const id=await pg.evaluate(()=>AW_REGISTER.list()[0].id);
 await pg.evaluate(()=>showPart(2)); await pg.evaluate(id=>AW_P2_OPEN(AW_REGISTER.get(id)),id); await pg.waitForTimeout(400);
 await pg.fill('#setupUen','202612345K'); await pg.fill('#setupDate','2026-12-01'); await pg.click('#setupGo'); await pg.waitForTimeout(2500);
 await pg.evaluate(()=>{document.getElementById('toFolder').checked=false;});
 let dls=[]; pg.on('download',d=>dls.push(d)); await pg.click('#genBtn'); await pg.waitForTimeout(7000);
 console.log('setup run:',dls.map(d=>d.suggestedFilename().slice(0,40)).join(' | '));
 const sh=dls.find(d=>/^07 -/.test(d.suggestedFilename())), cb=dls.find(d=>/^07A/.test(d.suggestedFilename()));
 const p1=path.resolve('e2e','share.xlsx'), p2=path.resolve('e2e','company.xlsx'); await sh.saveAs(p1); await cb.saveAs(p2);
 console.log('share sheets:',await sheets(fs.readFileSync(p1)),'| company sheets:',await sheets(fs.readFileSync(p2)));
 // reload both (company first, then share), transfer, generate
 await pg.reload(); await pg.waitForTimeout(400); await pg.evaluate(()=>showPart(2));
 await pg.setInputFiles('#file',[p2]); await pg.waitForTimeout(800); console.log('after company only:',await pg.$eval('#msg, .say, #p2msg',e=>e.innerText.slice(0,120)).catch(()=>'-'));
 await pg.setInputFiles('#file',[p1]); await pg.waitForTimeout(1500);
 console.log('holdings:',await pg.evaluate(()=>document.querySelectorAll('#holdings tr').length),'regs:',await pg.evaluate(()=>[...document.querySelectorAll('#regPicks input')].map(i=>i.dataset.reg).join(',')));
 await pg.evaluate(()=>{const s=document.getElementById('f_transfer_cert'); s.value=[...s.options].find(o=>/001/.test(o.textContent)).value; s.dispatchEvent(new Event('change',{bubbles:true}));});
 await pg.fill('#f_transfer_shares','1000'); await pg.fill('#f_transfer_date','2027-01-15'); await pg.fill('#f_transfer_to_name','XU BING'); await pg.fill('#f_transfer_to_idno','S7654321B'); await pg.fill('#f_transfer_to_addr','2 Sample Road'); await pg.waitForTimeout(400); await pg.click('#applyBtn'); await pg.waitForTimeout(400);
 dls=[]; await pg.click('#genBtn'); await pg.waitForTimeout(7000);
 console.log('case run:',dls.map(d=>d.suggestedFilename().slice(0,45)).join(' | '));
 const cb2=dls.find(d=>/company\.xlsx|Company Registers/.test(d.suggestedFilename())); if(cb2){const p3=path.resolve('e2e','company2.xlsx'); await cb2.saveAs(p3); const zz=await JSZip.loadAsync(fs.readFileSync(p3)); let t=''; for(const n of Object.keys(zz.files)){if(/worksheets\/sheet\d+\.xml$/.test(n))t+=await zz.file(n).async('string');} console.log('company2 has XU BING rds row:',/XU BING/.test(t),'sheets:',await sheets(fs.readFileSync(p3)));}
 await b.close(); return; // legacy checked already
 await pg.reload(); await pg.waitForTimeout(400); await pg.evaluate(()=>showPart(2));
 await pg.setInputFiles('#file',[path.resolve('e2e','book.xlsx')]); await pg.waitForTimeout(1500);
 await pg.evaluate(()=>{const s=document.getElementById('f_transfer_cert'); s.value=[...s.options].find(o=>/001/.test(o.textContent)).value; s.dispatchEvent(new Event('change',{bubbles:true}));});
 await pg.fill('#f_transfer_shares','500'); await pg.fill('#f_transfer_date','2027-02-01'); await pg.fill('#f_transfer_to_name','NEW HOLDER'); await pg.fill('#f_transfer_to_idno','S1111111A'); await pg.fill('#f_transfer_to_addr','3 Road'); await pg.waitForTimeout(400); await pg.click('#applyBtn'); await pg.waitForTimeout(400);
 dls=[]; await pg.click('#genBtn'); await pg.waitForTimeout(7000);
 console.log('legacy run:',dls.map(d=>d.suggestedFilename().slice(0,45)).join(' | '));
 for(const d of dls.filter(d=>/xlsx$/.test(d.suggestedFilename()))){const p=path.resolve('e2e','leg_'+d.suggestedFilename().slice(0,3)+'.xlsx'); await d.saveAs(p); console.log('  ',d.suggestedFilename().slice(0,40),'→',await sheets(fs.readFileSync(p)));}
 await b.close();
})();
