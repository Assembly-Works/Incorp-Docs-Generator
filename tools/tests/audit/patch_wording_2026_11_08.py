"""8 Nov 2026 audit — wording fixes in templates A, D, E: applied to the embedded
window.TEMPLATES (HTML), the stage-folder docx and the master pack, in one go."""
import io, re, base64, zipfile, sys, os
ROOT=os.path.dirname(os.path.abspath(__file__)); ROOT=os.path.abspath(os.path.join(ROOT,"..","..",".."))
HTML=os.path.join(ROOT,"Incorporation Docs Generator.html")
STAGE2=os.path.join(ROOT,"Client Documents by Stage","2 - Confirmation and signing pack (before lodging with ACRA)")
STAGE3=os.path.join(ROOT,"Client Documents by Stage","3 - Post-incorporation (once ACRA issues the UEN)")
MASTER=os.path.join(ROOT,"Client Documents by Stage","AW Master Incorp Template Pack.docx")
REPL={
 "A - Engagement Letter.docx":[
  ("a private limited company incorporated in Singapore","a private limited company to be incorporated in Singapore")],
 "D - Nominee Director Agreement.docx":[
  ("a company incorporated under the laws of Singapore (the “Company”)","a company to be incorporated under the laws of Singapore (the “Company”)")],
 "E - First Directors' Resolution.docx":[
  ("THAT the registered office of the Company be situated at «Registered_Office_Address», effective from the date of incorporation, be confirmed.",
   "THAT the registered office of the Company at «Registered_Office_Address», with effect from the date of incorporation, be and is hereby confirmed."),
  ("«Shares_Allotted» «Share_Class» share(s) were taken by the subscriber(s)","«Subscriber_Shares» were taken by the subscriber(s)")],
}
def patch_docx_bytes(b, pairs, label):
    zin=zipfile.ZipFile(io.BytesIO(b)); out=io.BytesIO(); zout=zipfile.ZipFile(out,"w")
    hits=0
    for it in zin.infolist():
        data=zin.read(it.filename)
        if it.filename=="word/document.xml":
            x=data.decode("utf-8")
            for a,bb in pairs:
                n=x.count(a)
                if n: x=x.replace(a,bb); hits+=n
            data=x.encode("utf-8")
        zout.writestr(it,data,compress_type=it.compress_type)
    zout.close(); print(f"  {label}: {hits} replacement(s)"); return out.getvalue(),hits
# 1. HTML embedded templates
s=io.open(HTML,encoding="utf-8").read()
for name,pairs in REPL.items():
    m=re.search(r'("%s": ")([A-Za-z0-9+/=]+)(")'%re.escape(name),s)
    assert m, name
    b=base64.b64decode(m.group(2)); nb,h=patch_docx_bytes(b,pairs,"HTML "+name)
    assert h, "no hit in embedded "+name
    s=s[:m.start(2)]+base64.b64encode(nb).decode()+s[m.end(2):]
io.open(HTML,"w",encoding="utf-8",newline="").write(s)
# 2. stage docx
for name,pairs in REPL.items():
    p=os.path.join(STAGE2 if name[0] in "ABCDF" else STAGE3,name)
    if not os.path.exists(p): print("  missing",p); continue
    nb,h=patch_docx_bytes(open(p,"rb").read(),pairs,"stage "+name)
    if h: open(p,"wb").write(nb)
# 3. master pack (all sections in one file)
allpairs=[pr for v in REPL.values() for pr in v]
if os.path.exists(MASTER):
    nb,h=patch_docx_bytes(open(MASTER,"rb").read(),allpairs,"master pack")
    if h: open(MASTER,"wb").write(nb)
print("done")
