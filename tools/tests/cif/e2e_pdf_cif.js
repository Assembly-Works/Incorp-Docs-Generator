const {chromium}=require('playwright');const path=require('path');
(async()=>{
 const b=await chromium.launch();const pg=await b.newPage();pg.on('pageerror',e=>console.log('PAGEERROR',e.message));pg.on('console',m=>{if(m.type()==='error')console.log('CONSOLE',m.text().slice(0,200));});
 await pg.goto('file://'+path.resolve(__dirname,'../../../Incorporation Docs Generator.html'));
 await pg.setInputFiles('#cifFiles',['pdf/filled - CIF New Incorporation (EN).pdf','pdf/filled - CIF Individual 1 (EN).pdf','pdf/filled - CIF Individual 2 (EN).pdf','pdf/filled - CIF Corporate Customer (EN).pdf']);
 await pg.waitForFunction(()=>document.getElementById('cifReview').style.display==='block'||/Could not/.test(document.getElementById('cifStatus').textContent),null,{timeout:60000});
 console.log('status:',await pg.$eval('#cifStatus',e=>e.textContent));
 console.log(await pg.$eval('#cifReview',e=>e.innerText.slice(0,2600)));
 await pg.evaluate(()=>applyCifPlan()); await pg.waitForTimeout(1000);
 console.log(await pg.evaluate(()=>({name:document.getElementById('company_name').value,fye:document.getElementById('fye_date').value,ssic:document.getElementById('ssic1').value+' '+document.getElementById('ssic1d').value,dirs:[...document.querySelectorAll('[data-kind=dir] .d_name')].map(i=>i.value),sh:[...document.querySelectorAll('[data-kind=sh] .s_shares')].map(i=>i.value),amt:[...document.querySelectorAll('[data-kind=sh] .s_amt')].map(i=>i.value)})));
 // scanned PDF: should fail gracefully (no internet here)
 await pg.setInputFiles('#cifFiles',['pdf/scanned - CIF Individual 1 (EN).pdf']); await pg.waitForTimeout(8000);
 console.log('scan status:',await pg.$eval('#cifStatus',e=>e.textContent));
 // ZH pdfs
 await pg.reload(); await pg.setInputFiles('#cifFiles',['pdf/filled - CIF New Incorporation (ZH).pdf','pdf/filled - CIF Individual (ZH).pdf']);
 await pg.waitForFunction(()=>document.getElementById('cifReview').style.display==='block',null,{timeout:60000});
 console.log(await pg.$eval('#cifReview',e=>e.innerText.split('\n').filter(l=>/Director 1|Shareholder 1|Company name|Nominee/.test(l)).join('\n')));
 await b.close();
})();
