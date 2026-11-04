const {chromium}=require('playwright');const path=require('path');const fs=require('fs');const JSZip=require(path.resolve('node_modules/jszip')||'jszip');
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({acceptDownloads:true});const pg=await ctx.newPage();
 pg.on('pageerror',e=>console.log('PAGEERROR',e.message));pg.on('dialog',d=>d.accept());
 const url='file://'+path.resolve(__dirname,"../../../Incorporation Docs Generator.html");
 await pg.goto(url);
 await pg.setInputFiles('#cifFiles',['filled - CIF New Incorporation (EN).docx','filled - CIF Individual 1 (EN).docx','filled - CIF Individual 2 (EN).docx','filled - CIF Corporate Customer (EN).docx']);
 await pg.waitForFunction(()=>document.getElementById('cifReview').style.display==='block');
 await pg.evaluate(()=>applyCifPlan()); await pg.waitForTimeout(1000);
 
 
 await pg.waitForTimeout(1200);
 console.log('progress 1:',await pg.$eval('#progress',e=>e.innerText));
 await pg.evaluate(()=>buildCrmDraft()); await pg.waitForTimeout(300);
 await pg.fill('#crmApprover','Joey Wong'); await pg.evaluate(()=>approveCrm()); await pg.waitForTimeout(300);
 console.log('crm banner:',await pg.$eval('#crmBox .banner',e=>e.innerText));
 console.log('progress 2:',await pg.$eval('#progress',e=>e.innerText));
 // edit a field -> stale
 await pg.fill('#co_phone','+65 9999 0000'); await pg.waitForTimeout(1500);
 console.log('after edit:',await pg.$eval('#crmBox .banner',e=>e.innerText));
 await pg.evaluate(()=>buildCrmDraft()); await pg.waitForTimeout(300);
 await pg.fill('#crmApprover','Joey Wong'); await pg.evaluate(()=>approveCrm()); await pg.waitForTimeout(300);
 console.log('re-approved:',await pg.$eval('#crmBox .banner',e=>e.innerText.slice(0,80)));
 // generate the pack (zip fallback)
 const [dl]=await Promise.all([pg.waitForEvent('download'),pg.evaluate(()=>generatePack())]);
 const zp=path.resolve('e2e',dl.suggestedFilename()); await dl.saveAs(zp);
 const z=await JSZip.loadAsync(fs.readFileSync(zp)); const names=Object.keys(z.files); console.log('pack files:',names.join(' | '));
 const crmName=names.find(n=>n.startsWith('CRM Record')); const crm=JSON.parse(await z.file(crmName).async('string')); console.log('CRM file status:',crm.status,crm.approved,'persons',crm.record.persons.length,'idNumber',crm.record.persons[0].idNumber,'dob',crm.record.persons[0].dateOfBirth);
 console.log('status line:',await pg.$eval('#status',e=>e.innerText.slice(0,200)).catch(()=>'')); 
 console.log('progress 3:',await pg.$eval('#progress',e=>e.innerText));
 // mark loaded
 await pg.fill('#crmLoader','Shining'); await pg.fill('#crmLoadRef','party 1234'); await pg.evaluate(()=>markCrmLoaded()); await pg.waitForTimeout(300);
 console.log('progress 4:',await pg.$eval('#progress',e=>e.innerText));
 // reload, reopen from sidebar, check tint persisted and crm panel
 await pg.reload(); await pg.waitForTimeout(500);
 const id=await pg.evaluate(()=>AW_REGISTER.list()[0].id);
 await pg.evaluate(id=>AW_REGISTER.open(id),id); await pg.waitForTimeout(500);
 console.log('after reload: tinted',await pg.evaluate(()=>document.querySelectorAll('.from-cif').length),'crm banner:',await pg.$eval('#crmBox .banner',e=>e.innerText.slice(0,120)));
 // Part 2: incorporate
 await pg.evaluate(()=>showPart(2)); await pg.evaluate(id=>AW_P2_OPEN(AW_REGISTER.get(id)),id); await pg.waitForTimeout(500);
 console.log('setup visible:',await pg.$eval('#setup',e=>e.style.display));
 await pg.fill('#setupUen','202645678K'); await pg.fill('#setupDate','2026-11-20'); await pg.click('#setupGo'); await pg.waitForTimeout(2500);
 console.log('work:',await pg.$eval('#work',e=>e.style.display), 'holdings rows',await pg.evaluate(()=>document.querySelectorAll('#holdings tr').length));
 await pg.evaluate(()=>{document.getElementById('toFolder').checked=false;});
 const dls=[]; pg.on('download',d=>dls.push(d));
 await pg.click('#genBtn'); await pg.waitForTimeout(6000);
 console.log('part2 downloads:',dls.map(d=>d.suggestedFilename()).join(' | '));
 const crmDl=dls.find(d=>d.suggestedFilename().startsWith('CRM Record')); if(crmDl){const p2=path.resolve('e2e','p2crm.json'); await crmDl.saveAs(p2); const j=JSON.parse(fs.readFileSync(p2)); console.log('P2 CRM file:',j.status,j.record.organisation.uen,j.record.organisation.incorporationDate,j.record.organisation.lifecycleStatus);}
 console.log('progress 5:',await pg.$eval('#progress',e=>e.innerText));
 console.log('rail:',await pg.$eval('#railList',e=>e.innerText));
 await pg.evaluate(()=>{window.prompt=()=>'Joey';markStep('crmuen');}); await pg.waitForTimeout(200);
 console.log('progress 6:',await pg.$eval('#progress',e=>e.innerText));
 await b.close();
})();
