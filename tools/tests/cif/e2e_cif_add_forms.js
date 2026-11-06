const {chromium}=require('playwright');const path=require('path');
(async()=>{
 const b=await chromium.launch();const pg=await b.newPage();pg.on('pageerror',e=>console.log('PAGEERROR',e.message));
 await pg.goto('file://'+path.resolve('out7.html'));
 await pg.setInputFiles('#cifFiles',['filled/co.docx']); await pg.waitForFunction(()=>document.getElementById('cifReview').style.display==='block');
 await pg.setInputFiles('#cifFiles',['pdf/ind1.pdf']); await pg.waitForTimeout(1500);
 await pg.setInputFiles('#cifFiles',['filled/ind2.docx','filled/corp.docx']); await pg.waitForTimeout(1500);
 console.log(await pg.$eval('#cifReview',e=>e.innerText.split('\n').filter(l=>/^Read|Director|Shareholder/.test(l)).join('\n')));
 await pg.evaluate(()=>removeCifFile('corp.docx')); await pg.waitForTimeout(300);
 console.log('after remove:',await pg.$eval('#cifReview',e=>e.innerText.split('\n').filter(l=>/^Read|Shareholder 3/.test(l)).join(' || ')));
 await b.close();
})();
