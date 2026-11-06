const {chromium}=require('playwright');const path=require('path');
(async()=>{
 const b=await chromium.launch();const pg=await b.newPage();pg.on('pageerror',e=>console.log('PAGEERROR',e.message));
 await pg.goto('file://'+path.resolve('out6.html'));
 await pg.setInputFiles('#cifFiles',['pdf/zh_co.pdf','pdf/zh_ind.pdf']);
 await pg.waitForFunction(()=>document.getElementById('cifReview').style.display==='block',null,{timeout:60000});
 console.log(await pg.$eval('#cifReview',e=>e.innerText.split('\n').slice(0,22).join('\n')));
 await b.close();
})();
