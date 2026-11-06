#!/usr/bin/env python3
"""Patch: CIF import + CRM draft/approve + process strip into Incorporation Docs Generator.html.
Every replacement must match exactly once or the script stops."""
import json, sys
SRC = sys.argv[1]; DST = sys.argv[2]
s = open(SRC, encoding="utf-8").read()
def rep(old, new, n=1):
    global s
    c = s.count(old)
    if c != n: raise SystemExit(f"expected {n} match, found {c}: {old[:90]!r}")
    s = s.replace(old, new)

# 1. CSS
rep(""".from-crm{background:#eaf3ff !important;box-shadow:inset 3px 0 0 #4a86d6}
</style>""",
""".from-crm{background:#eaf3ff !important;box-shadow:inset 3px 0 0 #4a86d6}
.from-cif{background:#eefbea !important;box-shadow:inset 3px 0 0 #3f9b55}
#cifCard.drop{outline:2px dashed #3f9b55;outline-offset:-6px;background:#f6fcf4}
#cifCard .btn,#crmCard .btn{background:var(--navy);color:#fff;border:0;border-radius:6px;padding:9px 16px;font-size:13.5px;font-weight:600;cursor:pointer}
#cifCard .btn:hover,#crmCard .btn:hover{background:var(--navy2)}
#cifCard .btn[disabled],#crmCard .btn[disabled]{background:#b9c2cf;cursor:not-allowed}
#cifCard .btn.ghost,#crmCard .btn.ghost{background:#fff;color:var(--navy);border:1px solid #c3ccd8}
#cifCard .meta,#crmCard .meta,#progress .meta{font-size:12px;color:var(--grey)}
#crmCard .mono{font-family:ui-monospace,Menlo,Consolas,monospace}
#crmCard .banner{display:block}
.cifT{width:100%;border-collapse:collapse;font-size:12.5px;margin-top:6px}
.cifT th{text-align:left;background:#eef2f8;color:var(--navy);padding:5px 8px;font-size:11.5px}
.cifT td{padding:5px 8px;border-bottom:1px solid #e6e9ef;vertical-align:top}
.crmgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(340px,1fr));gap:12px}
.crmgrid h4,#crmBox h4{margin:12px 0 4px;font-size:13px;color:var(--navy)}
.crmgrid>div{border:1px solid #e3e7ee;border-radius:8px;padding:8px 10px;background:#fbfcfe}
table.kv{width:100%;border-collapse:collapse;font-size:12.5px}
table.kv th{text-align:left;color:#5b6472;font-weight:600;padding:3px 6px 3px 0;width:38%;vertical-align:top}
table.kv td{padding:3px 0;vertical-align:top;word-break:break-word}
.progress{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin:-6px 0 16px;font-size:12px}
.progress .pname{font-weight:700;color:var(--navy);margin-right:6px}
.progress .step{background:#eef1f5;color:#5b6472;border-radius:14px;padding:3px 10px;white-space:nowrap}
.progress .step.done{background:var(--okbg);color:var(--ok)}
.progress .step a{color:var(--navy);font-weight:700;margin-left:4px}
.st.crm{background:#e8f0fb;color:#2c5aa0}
</style>""")

# 2. progress strip under the tabs
rep("""      <span>Register book, all four registers, share certificates</span></button>
  </div>

  <div id="part1">""",
"""      <span>Register book, all four registers, share certificates</span></button>
  </div>
  <div id="progress" class="progress" style="display:none"></div>

  <div id="part1">""")

# 3. CIF card before the company card
rep("""  <div id="pteSection">

  <!-- COMPANY -->""",
"""  <div id="pteSection">

  <!-- CLIENT INFORMATION FORM -->
  <div class="card" id="cifCard">
    <h2>Start from the signed Client Information Form <span class="pill">optional</span></h2>
    <p class="hint">Drop the completed CIFs here — the company form plus one Individual (or Corporate) form per director and shareholder, English or Chinese, in Word format. They are read in this browser; nothing is uploaded anywhere. Every value is listed beside the box it will fill <b>before</b> anything is filled, and filled boxes stay tinted green until someone edits them. A scanned PDF cannot be read — key it from the scan.</p>
    <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap">
      <input id="cifFiles" type="file" multiple accept=".docx" onchange="readCifFiles(this)">
      <span class="meta">Pick several at once (hold Ctrl / ⌘), add them one after another, or drag them onto this card — each selection is added to the forms already read.</span>
      <span id="cifStatus" class="meta"></span>
    </div>
    <div id="cifReview" style="display:none;margin-top:12px"></div>
  </div>

  <!-- COMPANY -->""")

# 4. CRM card after section 9
rep("""</div><!-- /pteSection -->""",
"""  <!-- AW CRM RECORD -->
  <div class="card" id="crmCard">
    <h2>10 · AW CRM record <span class="pill">draft → approve → load</span></h2>
    <p class="hint">Built from the checked intake above, not straight from the forms. The whole record is shown here — ID numbers and dates of birth included. Someone approves it by name; the approved record is written to the client folder as <span class="mono">CRM Record (COMPANY).json</span> with the pack and travels in the shared company list. Nothing on this page writes to the AW CRM itself: the approved file is what gets loaded, and that step is ticked here once it is done. If the intake changes after approval, the record has to be rebuilt and approved again.</p>
    <div style="margin-bottom:10px"><button class="btn" onclick="buildCrmDraft()">Build the CRM record from this intake</button></div>
    <div id="crmBox"></div>
  </div>
</div><!-- /pteSection -->""")

# 5. sidebar: meta/current, chip, progress, cif tint on open
rep("""  currentId:function(){ return currentId; },
  detach:function(){ currentId=null; },""",
"""  currentId:function(){ return currentId; },
  current:function(){ return currentId?byId(currentId):null; },
  /* the CIF import and the CRM record hang extra keys on the open company */
  meta:function(fields){
    autosave();
    if(!currentId)return null;
    const rec=byId(currentId); if(!rec)return null;
    for(const k in fields)rec[k]=fields[k];
    rec.updated=new Date().toISOString();
    put(rec); render(); return rec;
  },
  detach:function(){ currentId=null; },""")
rep("""      +`<span class="sub2"><span class="st ${st.cls}">${escapeHtml(st.text)}</span> `""",
"""      +`<span class="sub2"><span class="st ${st.cls}">${escapeHtml(st.text)}</span> `
      +(r.crm&&r.crm.status==="approved"?`<span class="st crm">CRM ${r.crm.loaded?"✓":"approved"}</span> `:"")""")
rep("""  const s=document.getElementById("railStatus");
  if(s&&status!==undefined)s.textContent=status||"";
}""",
"""  const s=document.getElementById("railStatus");
  if(s&&status!==undefined)s.textContent=status||"";
  if(window.renderProgress)renderProgress();
}""")
rep("""  if(rec.snap)restore(rec.snap);
  markCrmFields(rec);""",
"""  if(rec.snap)restore(rec.snap);
  markCrmFields(rec);
  if(window.markCifFields)markCifFields(rec);
  if(window.renderCrm)renderCrm();""")
# Part 2: carry the UEN into the approved CRM record so the write-back is ready
rep("""  markIncorporated:function(id,info){
    const rec=id?byId(id):null; if(!rec)return null;
    return patch(rec.id,{status:"incorporated",name:info.name||rec.name,""",
"""  markIncorporated:function(id,info){
    const rec=id?byId(id):null; if(!rec)return null;
    if(rec.crm&&rec.crm.record&&rec.crm.record.organisation){
      const o=rec.crm.record.organisation;
      o.uen=info.uen||o.uen||null; o.incorporationDate=info.date||o.incorporationDate||null; o.lifecycleStatus="live";
      rec.crm.history=(rec.crm.history||[]).concat([new Date().toISOString().slice(0,16).replace("T"," ")+" incorporated — UEN "+(info.uen||"")+" added to the record; write it back to the AW CRM"]);
    }
    return patch(rec.id,{status:"incorporated",name:info.name||rec.name,""")

# 6. the pack writes the CRM record file
rep("""    manifest.push({ref:`${ref}-DATA`,name:partN,
      note:"carries this intake into part 2 — keep it in the folder"});
""",
"""    manifest.push({ref:`${ref}-DATA`,name:partN,
      note:"carries this intake into part 2 — keep it in the folder"});
    /* the AW CRM record, as drafted or approved in section 10 */
    const crmF=window.crmFileForPack?window.crmFileForPack():null;
    if(crmF){
      add(crmF.name,crmF.text);
      const cst=(window.AW_REGISTER&&AW_REGISTER.current()||{}).crm||{};
      manifest.push({name:crmF.name,note:cst.status==="approved"?`approved by ${cst.approved.by} — load into the AW CRM`:"DRAFT — approve in section 10 before loading into the AW CRM"});
    }
""")

# 7. up() nudges the CRM staleness check
rep("""  if(window.updateRORCPreview)updateRORCPreview();
  renderAllotmentCheck();
}""",
"""  if(window.updateRORCPreview)updateRORCPreview();
  renderAllotmentCheck();
  if(window.crmTouch)crmTouch();
}""")

# 8. the module itself, after the sidebar IIFE
zh = json.load(open("cif_labels_zh.json", encoding="utf-8"))
mod = open("cif_module.js", encoding="utf-8").read()
mod += """
window.crmTouch=(function(){ let t=null; return function(){ clearTimeout(t); t=setTimeout(function(){ const b=document.getElementById("crmBox"); if(b&&b.innerHTML&&window.renderCrm)renderCrm(); },600); }; })();
document.addEventListener("DOMContentLoaded",function(){ if(window.renderCrm)renderCrm(); if(window.renderProgress)renderProgress(); });
"""
rep("""window.__intakeHistory={snapshot:snapshot,restore:restore,autosave:autosave,load:load};
})();
</script>""",
"""window.__intakeHistory={snapshot:snapshot,restore:restore,autosave:autosave,load:load};
})();
</script>
<script>window.CIF_LABELS_ZH=""" + json.dumps(zh, ensure_ascii=False) + """;</script>
<script>
""" + mod + """
</script>""")


# 9. Part 2 set-up run: the CRM record file goes out again, now with the UEN
rep("""      root.push({name:S.fileName||`07 - Company Registers (${safe}).xlsx`,
        blob:new Blob([reg],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"})});
    }""",
"""      root.push({name:S.fileName||`07 - Company Registers (${safe}).xlsx`,
        blob:new Blob([reg],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"})});
    }
    /* the AW CRM record, re-issued with the UEN and date so the write-back has a file to work from */
    if(S.fresh&&S.pid&&window.AW_REGISTER&&window.crmRecordFile){
      const rec0=window.AW_REGISTER.get(S.pid);
      if(rec0&&rec0.crm&&rec0.crm.record){
        const copy=JSON.parse(JSON.stringify(rec0)); const o=copy.crm.record.organisation;
        o.uen=S.incUen; o.incorporationDate=(S.incData&&S.incData.company&&S.incData.company.reg_date)||o.incorporationDate; o.lifecycleStatus="live";
        copy.crm.record.organisation.legalName=S.incName||o.legalName;
        const f=window.crmRecordFile(copy);
        if(f)root.push({name:f.name,blob:new Blob([f.text],{type:"application/json"})});
      }
    }""")

open(DST, "w", encoding="utf-8").write(s)
print("patched", len(s))
