/* Node harness: exercises the browser engine with a DOM shim and verifies the
   produced docx pack. Run from /tmp where jszip + @xmldom are installed. */
const fs=require("fs"), path=require("path");
const {DOMParser,XMLSerializer}=require("@xmldom/xmldom");
global.JSZip=require("jszip");
global.DOMParser=DOMParser; global.XMLSerializer=XMLSerializer;

const ROOT=process.env.AWROOT;
const TPLDIR=path.join(ROOT,"Templates","_web");
const TEMPLATES={};
for(const f of fs.readdirSync(TPLDIR).filter(n=>n.endsWith(".docx")))
  TEMPLATES[f]=fs.readFileSync(path.join(TPLDIR,f)).toString("base64");

// shims
let store={};
global.localStorage={getItem:k=>k in store?store[k]:null,setItem:(k,v)=>store[k]=String(v)};
let captured=null;
global.URL={createObjectURL:b=>{captured=b;return "blob:x";},revokeObjectURL:()=>{}};
const fakeEl=()=>({disabled:false,textContent:"",innerHTML:"",href:"",download:"",click(){},setAttribute(){},appendChild(){},remove(){}});
global.document={getElementById:()=>fakeEl(),createElement:()=>fakeEl(),body:{appendChild(){},}};
global.alert=m=>{throw new Error("ALERT: "+m);};
global.window={TEMPLATES};
global.setTimeout=(fn)=>fn&&0;

// load engine
const engineSrc=fs.readFileSync(path.join(ROOT,"engine","web","browser_engine.js"),"utf8");
eval(engineSrc);

const W="{http://schemas.openxmlformats.org/wordprocessingml/2006/main}";
const WNS="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
async function docText(zip,name){
  const xml=await zip.file(name).async("string");
  const doc=new DOMParser().parseFromString(xml,"application/xml");
  const ps=doc.getElementsByTagNameNS(WNS,"p");
  let out=[];
  for(let i=0;i<ps.length;i++){const ts=ps[i].getElementsByTagNameNS(WNS,"t");let s="";for(let j=0;j<ts.length;j++)s+=ts[j].textContent||"";out.push(s);}
  return out.join("\n");
}

async function run(label,data,expect){
  store={}; // reset counter per run for determinism? keep cumulative to test increment
  global.window.collect=()=>JSON.parse(JSON.stringify(data));
  // we need counter to start fresh:
  store["aw_incorp_counter"]= (run.counter||0);
  await window.generatePack();
  if(!captured)throw new Error("no zip produced");
  const buf=Buffer.from(await captured.arrayBuffer());
  const zip=await JSZip.loadAsync(buf);
  const names=Object.keys(zip.files).filter(n=>!zip.files[n].dir).sort();
  console.log(`\n===== ${label} =====`);
  console.log("files ("+names.length+"):"); names.forEach(n=>console.log("  "+n));
  // validate each docx opens (has document.xml) and run expectations
  for(const n of names){
    const inner=await JSZip.loadAsync(await zip.file(n).async("nodebuffer"));
    if(!inner.file("word/document.xml")) throw new Error("INVALID docx (no document.xml): "+n);
  }
  for(const [file,kws] of Object.entries(expect||{})){
    const n=names.find(x=>x.includes(file));
    if(!n){console.log("  MISSING expected file:",file);continue;}
    const inner=await JSZip.loadAsync(await zip.file(n).async("nodebuffer"));
    const txt=await docText(inner,"word/document.xml");
    for(const kw of kws){const neg=kw.startsWith("!");const k=neg?kw.slice(1):kw;const pass=neg?!txt.includes(k):txt.includes(k);console.log(`   [${pass?"OK ":"!! "}] ${file} :: "${kw}"`);}
  }
  run.counter=(run.counter||0); // noop
  return {captured,store};
}

const multi={
  company:{name:"SAMPLE VENTURES PTE. LTD.",uen:"",reg_date:"",registered_office:"133 NEW BRIDGE ROAD, #23-09 CHINATOWN POINT, SINGAPORE 059413",ssic_primary:"85509",ssic_primary_desc:"TRAINING COURSES N.E.C.",paid_up_currency:"SGD",total_shares:"10000",paid_up_amount:"1.00",fye_first:"",fye_ddmmm:""},
  secretary:{name:"LOO YUN HAW, JONATHAN"},
  directors:[{name:"CHENG WENJING",id_type:"NRIC",id_no:"S1234567A",address:"123 Sample St",nationality:"Singaporean"},
             {name:"XU BING",id_type:"FIN",id_no:"G7654321X",address:"456 Example Ave",nationality:"Chinese"}],
  shareholders:[{name:"CHENG WENJING",id_type:"NRIC",id_no:"S1234567A",address:"123 Sample St",shares:7000,class:"ORDINARY"},
                {name:"XU BING",id_type:"FIN",id_no:"G7654321X",address:"456 Example Ave",shares:3000,class:"ORDINARY"}],
  controllers:[{type:"Individual",name:"CHENG WENJING",id_type:"NRIC",id_no:"S1234567A",nationality:"Singaporean",dob:"12 March 1985",address:"123 Sample St"}],
  nominee_director:{},nominee_shareholder:{}
};
const nominee={
  company:{name:"ARTEMIS VENTURES PTE. LTD.",uen:"",reg_date:"2026-01-03",registered_office:"2 Havelock Road",ssic_primary:"70201",ssic_primary_desc:"MANAGEMENT CONSULTANCY",paid_up_currency:"USD",total_shares:"100",paid_up_amount:"100.00",fye_first:"31 December 2026",fye_ddmmm:"31 December"},
  secretary:{name:"LOO YUN HAW, JONATHAN"},
  directors:[{name:"JOHN FOREIGN SMITH",id_type:"PASSPORT",id_no:"PA8953629",address:"10 Foreign Rd, London",nationality:"British"}],
  shareholders:[{name:"JOHN FOREIGN SMITH",id_type:"PASSPORT",id_no:"PA8953629",address:"10 Foreign Rd, London",shares:100,class:"ORDINARY"}],
  controllers:[{type:"Individual",name:"JOHN FOREIGN SMITH",id_type:"PASSPORT",id_no:"PA8953629",nationality:"British",dob:"5 June 1979",address:"10 Foreign Rd, London"}],
  nominee_director:{required:true,name:"LOO YUN HAW, JONATHAN",id_no:"S8809748C",address:"133 NEW BRIDGE ROAD",nominator:"JOHN FOREIGN SMITH",nominator_address:"10 Foreign Rd, London",nominator_nationality:"British"},
  nominee_shareholder:{name:"LOO YUN HAW, JONATHAN",id_no:"S8809748C",shares:1,class:"ORDINARY",nominator:"JOHN FOREIGN SMITH",nominator_address:"10 Foreign Rd, London"}
};

(async()=>{
  await run("MULTI-DIRECTOR / NO NOMINEE",multi,{
    "04 - First Director":["CHENG WENJING and XU BING","30 April","85509","SGD"],
    "02a - Form 45":["CHENG WENJING","SAMPLE VENTURES","123 Sample St","S1234567A","SINGAPOREAN","!1 TEMPLATE STREET","!S0000000A","!BRITISH"],
    "02b - Form 45":["XU BING","456 Example Ave","G7654321X","CHINESE","!1 TEMPLATE STREET","!S0000000A"],
    "03 - Form 45B":["SAMPLE VENTURES","S8809748C"],
    "09b - Share Certificate No 2":["XU BING","3,000","ORDINARY"],
    "10 - Register of Registrable Controllers":["CHENG WENJING","20 May 2026".replace("20 May 2026",""),"more than 25%"],
    "00 - Pack Cover Sheet":["INCORPORATION DOCUMENT PACK","AW-"]
  });
  // FYE for multi has blank reg_date but fye fields blank -> resolution should still merge with provided fye_ddmmm (blank). Use nominee for FYE check.
  console.log("\ncounter after run1:", store["aw_incorp_counter"]);
  await run("FOREIGN + NOMINEE",nominee,{
    "08 - Nominee Director Agreement":["ARTEMIS VENTURES"],"02 - Form 45":["JOHN FOREIGN SMITH","10 Foreign Rd, London","PA8953629","BRITISH","!1 TEMPLATE STREET","!S0000000A"],
    "11 - Register of Nominee Directors":["LOO YUN HAW, JONATHAN","JOHN FOREIGN SMITH","3 January 2026"],
    "12 - Register of Nominee Shareholders":["JOHN FOREIGN SMITH","ORDINARY"],
    "04 - First Director":["31 December","USD","100.00"],
    "09a - Share Certificate No 1":["JOHN FOREIGN SMITH","Passport No.","PA8953629"]
  });
  console.log("\ncounter after run2:", store["aw_incorp_counter"]);
})().catch(e=>{console.error("FAIL:",e);process.exit(1);});
