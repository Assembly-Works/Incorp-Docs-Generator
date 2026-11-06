const {chromium}=require('playwright');const path=require('path');
(async()=>{
 const b=await chromium.launch();const pg=await b.newPage();pg.on('pageerror',e=>console.log('PAGEERROR',e.message));pg.on('console',m=>{if(m.type()==='error')console.log('CONSOLE',m.text().slice(0,200))});
 await pg.goto('file://'+path.resolve('out6.html'));
 await pg.setInputFiles('#cifFiles',['pdf/co.pdf','pdf/ind1.pdf','pdf/ind2.pdf','pdf/corp.pdf']);
 await pg.waitForFunction(()=>document.getElementById('cifReview').style.display==='block'||/Could not|Skipped/.test(document.getElementById('cifStatus').textContent),null,{timeout:60000});
 console.log('status:',await pg.$eval('#cifStatus',e=>e.textContent));
 console.log(await pg.$eval('#cifReview',e=>e.innerText));
 const r=await pg.evaluate(()=>window.__cifReads.map(x=>({form:x.form,title:x.title.slice(0,80),n:Object.keys(x.rows).length,sample:Object.entries(x.rows).filter(([k,v])=>v&&String(v).length).slice(0,40),tables:x.tables.map(t=>t.slice(0,4))})));
 console.log(JSON.stringify(r,null,1).slice(0,6000));
 await b.close();
})();
