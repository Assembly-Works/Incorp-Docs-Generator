#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ACRA Register of Members (PDF)  ->  07 - Company Registers (COMPANY).xlsx

Opens a register book for a company that already exists, from the only
authoritative source we can get without the client's own file: ACRA's ROM.

WHAT THE ROM GIVES US            WHAT IT DOES NOT
  members, current holdings        share certificate numbers  (ACRA has none)
  class and currency               the certificate chain      (only lodged events)
  amount paid per acquisition      directors                  (different register)
  date entered / date ceased       nominee/nominator details  (only a Y/N trust flag)
  nationality, ID and type         date of birth
  "shares held in trust" Y/N       buy-backs and reductions   (not lodgement types)

So: everything derivable is written, everything else is left blank and the
company is flagged incomplete.  History is never invented — one HISTORY line
says the register was opened from the ROM as at its own date.
"""
import re, sys, subprocess, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side

MONTHS = dict(JAN=1,FEB=2,MAR=3,APR=4,MAY=5,JUN=6,JUL=7,AUG=8,SEP=9,OCT=10,NOV=11,DEC=12)

def pdftext(path):
    return subprocess.run(["pdftotext","-layout",path,"-"],
                          capture_output=True,text=True,check=True).stdout

def dfmt(s):
    """'21 MAR 2023' -> '21 March 2023'.  Anything else comes back untouched."""
    m=re.match(r"^\s*(\d{1,2})\s+([A-Z]{3})\s+(\d{4})\s*$",s or "")
    if not m: return (s or "").strip()
    d=datetime.date(int(m.group(3)),MONTHS[m.group(2)],int(m.group(1)))
    return "%d %s %d"%(d.day,d.strftime("%B"),d.year)

def field(block,label):
    m=re.search(r"^%s\s*\[?\d?\]?\s*:\s*(.+?)\s*$"%re.escape(label),block,re.M)
    return m.group(1).strip() if m else ""

ID_LABEL={"NRIC":"NRIC No.","FIN":"FIN No.","PASSPORT":"Passport No.",
          "UEN":"UEN","COMPANY":"Company Registration No."}
def id_label(idtype):
    t=(idtype or "").upper()
    for k,v in ID_LABEL.items():
        if k in t: return v
    return "ID / UEN No."

# The shares-history table is fixed-width, and its columns can be empty. Reading
# it by "the next number on the line" puts Amount Paid in the Transferred Out
# column the moment a row has no transfer — which is exactly the row that
# matters. So the header's own character offsets decide which column a value is
# in, the way a person reading the page does.
COLS=[("acquired","Acquired[3]"),("out","Transferred"),("paid","Paid[1]"),
      ("post","Post Filing"),("who","Transferee[4]")]
def history_rows(block):
    lines=block.splitlines()
    hdr=[i for i,l in enumerate(lines) if "Acquired[3]" in l]
    if not hdr: return []
    h=lines[hdr[0]]; top=lines[hdr[0]-1] if hdr[0] else ""
    at={key:h.index(lab) for key,lab in COLS if lab in h}
    at["date"]=h.index("Date") if "Date" in h else 0
    at["txn"]=h.index("Number") if "Number" in h else 0
    if "Currency" in top: at["currency"]=top.index("Currency")
    at["sn"]=0
    rows=[]
    for ln in lines[hdr[0]+1:]:
        if not re.match(r"\s*\d+\s",ln): continue
        cells={}
        for m in re.finditer(r"\S+(?: \S+)*?(?=\s{2,}|$)",ln):
            tok=m.group(0).strip()
            if not tok: continue
            key=min(at,key=lambda k:abs(at[k]-m.start()))
            cells[key]=(cells.get(key,"")+" "+tok).strip()
        d=re.search(r"\d{1,2} \w{3} \d{4}",ln)
        rows.append({"date":dfmt(d.group(0)) if d else "",
                     "txn":cells.get("txn",""),
                     "acquired":cells.get("acquired",""),
                     "out":cells.get("out",""),
                     "paid":cells.get("paid",""),
                     "post":cells.get("post",""),
                     "who":cells.get("who","")})
    return rows

def parse(text):
    head=text.split("Particulars of Members")[0]
    co={"name":field(head,"Name of Company"),
        "address":field(head,"Address"),
        "uen":field(head,"UEN").split()[0] if field(head,"UEN") else "",
        "type":"", "status":"", "status_date":""}
    m=re.search(r"UEN\s*:\s*(\S+)\s+Company Type\s*:\s*(.+?)\s*$",head,re.M)
    if m: co["uen"],co["type"]=m.group(1),m.group(2).strip()
    m=re.search(r"Status\s*:\s*(.+?)\s+Date of Status\s*:\s*(.+?)\s*$",head,re.M)
    if m: co["status"],co["status_date"]=m.group(1).strip(),dfmt(m.group(2))
    m=re.search(r"Authentication no\.\s*:\s*(\S+)",text)
    co["auth"]=m.group(1) if m else ""
    m=re.search(r"^\s*Date:\s*(\d{1,2} \w{3} \d{4})\s*$",text,re.M)
    co["as_at"]=dfmt(m.group(1).upper()) if m else ""

    chunks=text.split("Present Full Name")[1:]
    members=[]
    for ch in chunks:
        ch="Present Full Name"+ch
        mem={"name":field(ch,"Present Full Name"),
             "type":field(ch,"Type of Member"),
             "address":field(ch,"Address"),
             "idno":field(ch,"Identification Number/UEN"),
             "idtype":field(ch,"Identification Type"),
             "nationality":field(ch,"Nationality/Citizenship"),
             "entered":"","ceased":"","holdings":[],"acquired":[]}
        m=re.search(r"Date Entered as a Member\s+Date Ceased as a Member\s*\n\s*"
                    r"(\d{1,2} \w{3} \d{4})\s*(\d{1,2} \w{3} \d{4})?",ch)
        if m:
            mem["entered"]=dfmt(m.group(1)); mem["ceased"]=dfmt(m.group(2) or "")
        hold=re.search(r"Current Holding(.*?)(?:Shares History|Stock Details|$)",ch,re.S)
        if hold:
            for ln in hold.group(1).splitlines():
                r=re.match(r"\s*(\d+)\s+([A-Z]{3})\s+([A-Z ]+?)\s{2,}([\d,]+)\s+([\d,]+)"
                           r"(?:\s+.*?)?\s+([YN])\s*$",ln)
                if r:
                    mem["holdings"].append({"currency":r.group(2),
                        "class":r.group(3).strip(),
                        "shares":int(r.group(4).replace(",","")),
                        "paid":r.group(5),"trust":r.group(6)})
        hist=re.search(r"Shares History \(Ordinary Shares\)(.*?)(?:Shares History \(Preference"
                       r"|Stock Details|$)",ch,re.S)
        if hist:
            mem["acquired"]=history_rows(hist.group(1))
        if mem["name"]: members.append(mem)
    return co,members

# ── the workbook ────────────────────────────────────────────────────────────
RSC=["Certificate No.","Class","No. of Shares","Company Name","Company UEN","Share Issued to",
"Identification type","Identification Number","Address","Portfolio","Date Issued","Status",
"Details of transfers (e.g. transferor name,date of transfer)","New Certificate Number",
"Certificate Surrendered Number"]
STATUSES=[("Active","The share certificate is considered active when the shareholder continues to hold the shares without any changes in ownership."),
("Surrendered","Similar to the “Cancelled” status, this status indicates that the shareholder has willingly surrendered their share certificate and ownership rights."),
("Repurchased","In some cases, a company may buy back its own shares from shareholders. The share certificate's status would be marked as “Repurchased.”"),
("Unclaimed","If a shareholder's contact information is outdated or incorrect, and the company is unable to reach them for an extended period, the share certificate may be considered “Unclaimed.”"),
("Transferee Pending","When a share transfer is initiated but not yet completed, the status may be temporarily listed as “Transferee Pending.”")]
HDR=Font(bold=True)
def sheet(wb,name,headers,rows,widths):
    ws=wb.create_sheet(name) if wb.sheetnames!=["Sheet"] else wb.active
    if ws.title=="Sheet": ws.title=name
    ws.append(headers)
    for c in ws[1]: c.font=HDR; c.alignment=Alignment(wrap_text=True,vertical="top")
    for r in rows: ws.append(r)
    for i,w in enumerate(widths,1): ws.column_dimensions[chr(64+i) if i<27 else "A"+chr(38+i)].width=w
    return ws

def build(co,members,out):
    wb=openpyxl.Workbook()
    cert=0; folio=0; reg=[]; ctrl=[]; ns=[]; notes=[]
    live_total=sum(h["shares"] for m in members for h in m["holdings"])
    for m in members:
        folio+=1
        for h in (m["holdings"] or [{"class":"ORDINARY","shares":0,"paid":"0","trust":"N","currency":"SGD"}]):
            cert+=1
            ceased=bool(m["ceased"])
            shares=h["shares"]
            if ceased or shares==0:
                acq=sum(int(a["acquired"].replace(",","")) for a in m["acquired"] if a["acquired"])
                out_rows=[a for a in m["acquired"] if a["out"]]
                if ceased and not out_rows and acq:
                    notes.append("%s ceased to be a member on %s holding %s, but the ROM shows no "
                        "transfer out for the %s shares acquired on %s. The ROM lists only "
                        "incorporation, amalgamation, allotment and transfer lodgements, so a "
                        "buy-back or a capital reduction would not appear here. Confirm the "
                        "mechanism from the company's own records before relying on this row."
                        %(m["name"],m["ceased"],"{:,}".format(shares),"{:,}".format(acq),
                          m["acquired"][0]["date"]))
                detail=("Ceased to be a member on %s per ACRA Register of Members as at %s. "
                        "Mechanism not shown in the ROM — to be confirmed."%(m["ceased"],co["as_at"])
                        if ceased else "No shares held as at %s per ACRA Register of Members."%co["as_at"])
                status="Surrendered"
                shown=sum(int(a["acquired"].replace(",","")) for a in m["acquired"] if a["acquired"]) or shares
            else:
                detail=""; status="Active"; shown=shares
            reg.append([("%03d"%cert),h["class"],shown,co["name"],co["uen"],m["name"],
                        id_label(m["idtype"]),m["idno"],m["address"],str(folio),
                        m["entered"],status,detail,"",""])
            if h.get("trust")=="Y":
                ns.append([str(len(ns)+1),m["name"],m["idno"],"{:,}".format(shares),h["class"],
                           "","",m["entered"],m["ceased"] or "—"])
        # registrable controller on the shareholding limb only
        pct=(sum(h["shares"] for h in m["holdings"])/live_total) if live_total else 0
        was=sum(int(a["acquired"].replace(",","")) for a in m["acquired"] if a["acquired"])
        if pct>=0.25 or (m["ceased"] and was):
            corp="INDIVIDUAL" not in (m["type"] or "").upper()
            ctrl.append([str(len(ctrl)+1),m["name"],"Corporate" if corp else "Individual","—",
                         m["address"],m["nationality"] or "—",m["idno"],"—",
                         m["entered"] or "—",m["ceased"] or "—"])

    sheet(wb,"REGISTER",RSC,reg,[14,12,14,26,14,26,17,20,42,10,16,14,44,20,24])
    sheet(wb,"STATUS",["Status","Meaning"],[list(s) for s in STATUSES],[20,110])
    paid=sum(int(str(h["paid"]).replace(",","")) for m in members for h in m["holdings"] if h.get("paid"))
    sheet(wb,"COMPANY",["Field","Value"],[
        ["Company name",co["name"]],["Company UEN",co["uen"]],
        ["Date of incorporation",co["status_date"]],
        ["Registered office",co["address"]],
        ["Company type",co["type"]],["Status",co["status"]],
        ["Currency",members[0]["holdings"][0]["currency"] if members and members[0]["holdings"] else "SGD"],
        ["Total shares issued","{:,}".format(live_total)],
        ["Paid-up capital","{:,}".format(paid)],
        ["Opened from","ACRA Register of Members as at %s, authentication no. %s"%(co["as_at"],co["auth"])],
        ["Register status","INCOMPLETE — opened from the ROM. Certificate numbers, dates of birth, "
                           "nominee particulars and the register of directors are not in the ROM."],
    ],[38,90])
    sheet(wb,"CONTROLLERS",["No.","Full name","Type","Aliases",
        "Residential / Registered office address","Nationality / Jurisdiction","ID / UEN no.",
        "Date of birth","Date became controller","Date ceased"],ctrl,[6,30,13,20,44,22,20,16,22,16])
    sheet(wb,"NOMINEE DIRECTORS",["No.","Nominee director name","ID / passport no.",
        "Nominator name","Nominator address","Nominator nationality / jurisdiction",
        "Date became nominee","Date ceased"],[],[6,32,22,30,44,26,22,16])
    sheet(wb,"NOMINEE SHAREHOLDERS",["No.","Nominee shareholder name","ID / UEN no.",
        "No. of shares held","Class","Nominator name","Nominator address","Date became nominee",
        "Date ceased"],ns,[6,32,20,16,12,30,44,22,16])
    sheet(wb,"HISTORY",["No.","Date","Event","What happened","Certificates issued",
        "Certificates closed","Registers updated","Documents","Recorded on"],
        [["1",co["as_at"],"Register opened",
          "Register opened from the ACRA Register of Members as at %s (authentication no. %s). "
          "No earlier history is recorded here because the ROM does not carry it."
          %(co["as_at"],co["auth"]),"","","All","ACRA Register of Members",
          datetime.date.today().strftime("%-d %B %Y")]],[6,18,26,80,20,20,34,40,16])
    wb.save(out)
    return reg,ctrl,ns,notes

if __name__=="__main__":
    txt=pdftext(sys.argv[1])
    co,members=parse(txt)
    reg,ctrl,ns,notes=build(co,members,sys.argv[2])
    print("COMPANY:",co["name"],co["uen"],"| ROM as at",co["as_at"])
    print("MEMBERS:",len(members))
    for m in members:
        print("  -",m["name"],"|",m["idtype"],m["idno"],"|",m["nationality"],
              "| entered",m["entered"],"| ceased",m["ceased"] or "—",
              "|",[(h["class"],"{:,}".format(h["shares"]),"trust="+h["trust"]) for h in m["holdings"]])
    print("REGISTER rows:",len(reg))
    for r in reg: print("   ",r[0],r[1],"{:,}".format(r[2]),r[5],"|",r[11],"|",r[12][:70])
    print("CONTROLLERS:",[(c[1],c[8],c[9]) for c in ctrl])
    print("NOMINEE SHAREHOLDERS:",len(ns))
    for n in notes: print("\n!! FLAG:",n)
