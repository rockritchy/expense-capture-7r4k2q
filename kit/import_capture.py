#!/usr/bin/env python3
"""Turn an 'Expense Capture' phone export (.json) into receipt files + an intake sheet.
Handles image photos AND pdf/scan attachments, MULTIPLE attachments per expense, plus
foreign-currency entries. Usage: python import_capture.py export.json OUTDIR

Attachments: each entry may carry `attachments` (a list of {data, name}) — e.g. a receipt
AND a bank statement for the same expense. Legacy exports with a single `photo` still work.
Each attachment is decoded to its own receipt file (suffixed _1, _2, … when there is more
than one), and the count is noted in the Business Purpose column.

Foreign currency: each entry may carry currency / foreignAmount / rate / estUSD / actualUSD.
The intake Amount is the USD value the form uses = actualUSD if present, else estUSD,
else the legacy 'amount'. Estimate-only entries (no actualUSD yet) are FLAGGED in the
Business Purpose column and listed at the end so they can be reconciled to the bank
statement before the report is finalized.

Mileage: entries with category "Mileage" get the number moved to the Miles column (Amount
left blank, no receipt needed), ready for fill_expense_report.py.
Trip sheet: a starter "Trip" sheet is created (Employee Name, Business Days, Personal Days,
Trip Purpose). Fill it in before running fill_expense_report.py; pass --name to prefill
the employee name: python import_capture.py export.json OUTDIR [--name "First Last"]"""
import sys, os, json, base64, re
from openpyxl import Workbook
CAT={"Uber/Taxi":"Taxi/Limo","Hotel":"Lodging","Drinks":"Entertainment"}
HEADERS=["Date","City & State","Type","Category","Amount","Paid With","Attendees","Party #","Business Purpose","Receipt?","Miles"]

def fnum(v):
    try: return float(v)
    except (TypeError, ValueError): return 0.0

def atts_of(e):
    """List of attachments for an entry; supports new `attachments` list and legacy `photo`."""
    a=e.get("attachments")
    if isinstance(a,list) and a: return a
    p=e.get("photo")
    return [{"data":p,"name":e.get("photoName","")}] if p else []

def usd_value(e):
    """USD amount the expense form should use: actual > estimate > legacy amount."""
    if fnum(e.get("actualUSD")) > 0: return fnum(e.get("actualUSD"))
    if fnum(e.get("estUSD")) > 0:    return fnum(e.get("estUSD"))
    return fnum(e.get("amount"))

def is_est_only(e):
    cur = (e.get("currency") or "USD").upper()
    return cur != "USD" and not (fnum(e.get("actualUSD")) > 0)

def fx_note(e):
    """Human-readable currency note for the Business Purpose column."""
    cur = (e.get("currency") or "USD").upper()
    if cur == "USD": return ""
    fa = fnum(e.get("foreignAmount") or e.get("amount"))
    rate = e.get("rate")
    parts = ["paid %.2f %s" % (fa, cur)]
    if fnum(rate) > 0: parts.append("@ %s" % rate)
    parts.append("est $%.2f" % fnum(e.get("estUSD")))
    if fnum(e.get("actualUSD")) > 0:
        parts.append("actual $%.2f" % fnum(e.get("actualUSD")))
        return "[FX: %s]" % "; ".join(parts)
    return "[FX EST — NEEDS ACTUAL USD: %s]" % "; ".join(parts)

def main(jpath,outdir,name=""):
    os.makedirs(outdir,exist_ok=True)
    data=json.load(open(jpath)); ents=data.get("entries",[])
    wb=Workbook(); ws=wb.active; ws.title="Expenses"
    ws.append([data.get("trip","Trip")+" — imported from phone"]); ws.append(HEADERS)
    flagged=[]
    for i,e in enumerate(ents,1):
        cat=CAT.get(e.get("category",""),e.get("category","Other")); note=e.get("note","")
        atts=atts_of(e); rec="N"; written=0
        base=re.sub(r'[^a-z0-9]+','-',(e.get("category","")+"-"+note).lower())[:30].strip('-') or "item"
        for k,att in enumerate(atts,1):
            data_url=att.get("data") if isinstance(att,dict) else att
            m=re.match(r"data:([\w/]+);base64,(.+)",data_url or "",re.S)
            if not m: continue
            mime=m.group(1); ext="pdf" if "pdf" in mime else mime.split("/")[-1].replace("jpeg","jpg")
            suffix="" if len(atts)==1 else "_%d"%k
            fn="receipt_%02d_%s%s.%s"%(i,base,suffix,ext)
            open(os.path.join(outdir,fn),"wb").write(base64.b64decode(m.group(2)))
            rec="Y"; written+=1
        fx=fx_note(e)
        extra=(" [%d files attached]"%written) if written>1 else ""
        purpose=(note+(" "+fx if fx else "")+extra).strip()
        if cat.lower()=="mileage":
            miles=fnum(e.get("miles")) or fnum(e.get("amount"))
            ws.append([e.get("date",""),e.get("city",""),e.get("category",""),"Mileage",
                       None,e.get("paid","Cash"),"Self",1,purpose,"",miles or None])
            if not miles: print("  NOTE: mileage entry row %d has no miles - ask the user"%i)
            continue
        ws.append([e.get("date",""),e.get("city",""),e.get("category",""),cat,
                   round(usd_value(e),2),e.get("paid","Cash"),"Self",1,purpose,rec,""])
        if is_est_only(e):
            flagged.append((i,e.get("date",""),(e.get("currency") or "").upper(),
                            fnum(e.get("foreignAmount") or e.get("amount")),round(fnum(e.get("estUSD")),2),note))
    t=wb.create_sheet("Trip")
    for k,v in (("Employee Name",name or None),("Business Days",None),("Personal Days",None),
                ("Trip Purpose",data.get("trip") or None)):
        t.append([k,v])
    t.column_dimensions["A"].width=16; t.column_dimensions["B"].width=40
    out=os.path.join(outdir,"Expense Intake.xlsx"); wb.save(out)
    print("Imported %d expenses -> %s"%(len(ents),out)); print("Receipts + intake saved in:",outdir)
    todo=[k for k,v in (("Employee Name",name),("Business Days",0),("Personal Days",0)) if not v]
    print("Trip sheet created: fill in %s and confirm Trip Purpose before building the form."%", ".join(todo))
    if flagged:
        print("\n*** %d ESTIMATE-ONLY ITEM(S) — enter ACTUAL USD from the bank statement before finalizing: ***"%len(flagged))
        for i,d,cur,fa,est,nt in flagged:
            print("  row %2d  %s  %.2f %s  est $%.2f  — %s"%(i,d,fa,cur,est,nt))
    else:
        print("No estimate-only items — every foreign entry has an actual USD amount (or all USD).")
if __name__=="__main__":
    a=sys.argv[1:]; nm=""
    if "--name" in a: i=a.index("--name"); nm=a[i+1]; del a[i:i+2]
    main(a[0],a[1],nm)
