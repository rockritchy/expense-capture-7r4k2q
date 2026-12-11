#!/usr/bin/env python3
"""Pacificor Expense Report builder.
Reads 'Expense Intake.xlsx' (one row per receipt) -> writes a filled copy of the
blank Pacificor T&E form:
  - Page 2 / Section 6 = itemized ledger (one numbered line per receipt)
  - Page 1 grid = category x day roll-up with summed amounts + source ref #s
  - Dates row 5, City/State row 6, everything in Section 1 (Section 3 is not used)
  - Missing-receipt items get a Section 7 note
  - COMPANY-CARD rows are EXCLUDED: they go on the Wells Fargo card statement
    (annotate_card_statement.py), never on the T&E form
  - >7 days or >17 lines spill into Part II, III, ...
  - Mileage rate is set PER DAY from the IRS schedule passed with --mileage-rates
    (look it up online at build time; the template's own rate is only a fallback)
Usage: python fill_expense_report.py INTAKE.xlsx BLANK_FORM.xlsx OUTPUT_BASENAME
         [--mileage-rates "2026-01-01=0.725,2026-07-01=0.76"]
  Each entry = effective date = $/mile; a day uses the latest rate on or before it.
"""
import sys, datetime
from openpyxl import load_workbook

ROW = {"Breakfast":9,"Lunch":10,"Dinner":11,"Entertainment":12,"Lodging":14,
 "Other Incidentals":15,"Travel Communications":16,"Airfare":17,"Auto Rental":18,
 "Gas-Rental Car":19,"Parking":20,"Meals-Local 100%":21,"Taxi/Limo":23,
 "Cell Phone":24,"Home Office Telephone":25,"Seminar/Convention Fee":26,
 "Tolls":27,"Other":28}
MILEAGE="Mileage"
TYPE_RULES=[("seat","Other"),("bag","Other"),("baggage","Other"),("wifi","Other"),
 ("car rental","Auto Rental"),("rental car","Gas-Rental Car"),("coffee","Breakfast"),
 ("flight","Airfare"),("airfare","Airfare"),("airline","Airfare"),
 ("uber","Taxi/Limo"),("lyft","Taxi/Limo"),("taxi","Taxi/Limo"),("limo","Taxi/Limo"),
 ("cab","Taxi/Limo"),("breakfast","Breakfast"),("lunch","Lunch"),("dinner","Dinner"),
 ("drinks","Entertainment"),("entertainment","Entertainment"),("bar","Entertainment"),
 ("hotel","Lodging"),("lodging","Lodging"),("room","Lodging"),("parking","Parking"),
 ("gas","Gas-Rental Car"),("fuel","Gas-Rental Car"),("rental","Auto Rental"),
 ("toll","Tolls"),("cell","Cell Phone"),("phone","Travel Communications"),
 ("registration","Seminar/Convention Fee"),("conference","Seminar/Convention Fee"),
 ("seminar","Seminar/Convention Fee"),("mileage","Mileage"),("miles","Mileage")]
DAY_COLS=[("G","F"),("I","H"),("K","J"),("M","L"),("O","N"),("Q","P"),("S","R")]
MAX_DAYS=len(DAY_COLS)
SEC6_ROWS=list(range(3,20)); MAX_LINES=len(SEC6_ROWS)

MILEAGE_RATES=[]  # [(date, rate)] sorted; empty = keep template rate

def parse_rates(spec):
    out=[]
    for part in (spec or "").split(","):
        if not part.strip(): continue
        d,r=part.split("=")
        out.append((datetime.datetime.strptime(d.strip(),"%Y-%m-%d").date(),float(r)))
    return sorted(out)

def rate_for(d):
    best=None
    for eff,r in MILEAGE_RATES:
        if eff<=d: best=r
    if best is None and MILEAGE_RATES:
        raise ValueError("No mileage rate effective on %s; add an earlier rate"%d)
    return best

def cents(r):
    c=round(r*100,2); return ("%g"%c)

def norm(s): return "" if s is None else str(s).strip()

def to_date(v):
    if isinstance(v,datetime.datetime): return v.date()
    if isinstance(v,datetime.date): return v
    if v is None or norm(v)=="": return None
    for fmt in ("%m/%d/%Y","%m/%d/%y","%Y-%m-%d","%m-%d-%Y","%m-%d-%y"):
        try: return datetime.datetime.strptime(norm(v),fmt).date()
        except ValueError: pass
    raise ValueError("Unrecognized date: %r"%(v,))

def category_for(exp):
    c=norm(exp["category"])
    if c: return c
    t=norm(exp["type"]).lower()
    for k,cat in TYPE_RULES:
        if k in t: return cat
    return "Other"

def read_intake(path):
    wb=load_workbook(path,data_only=True); ws=wb["Expenses"]
    hdr=1
    for r in range(1,6):
        vals=[norm(c.value).lower() for c in ws[r]]
        if "date" in vals and "amount" in vals: hdr=r; break
    headers=[norm(c.value).lower() for c in ws[hdr]]
    idx={h:i for i,h in enumerate(headers)}
    def g(row,*names):
        for n in names:
            if n in idx and idx[n]<len(row): return row[idx[n]]
        return None
    exps=[]
    for row in ws.iter_rows(min_row=hdr+1,values_only=True):
        if row is None or all(c is None or norm(c)=="" for c in row): continue
        amt=g(row,"amount","$ amount","$"); dt=g(row,"date")
        if amt is None and dt is None: continue
        exps.append({"date":to_date(dt),
            "city":norm(g(row,"city & state","city and state","city")),
            "type":norm(g(row,"type")),"category":norm(g(row,"category")),
            "amount":float(amt) if amt not in (None,"") else 0.0,
            "paid":norm(g(row,"paid with","paid","payment")) or "Cash",
            "attendees":norm(g(row,"attendees","who","names")) or "Self",
            "party":g(row,"party #","party","no. in party") or 1,
            "purpose":norm(g(row,"business purpose","purpose")),
            "receipt":norm(g(row,"receipt?","receipt")) or "Y",
            "miles":g(row,"miles")})
    trip={}
    if "Trip" in wb.sheetnames:
        for row in wb["Trip"].iter_rows(values_only=True):
            if row and row[0] is not None:
                trip[norm(row[0]).lower()]=row[1] if len(row)>1 else None
    return exps,trip

def fmt_amt(vals):
    return round(vals[0],2) if len(vals)==1 else "="+"+".join(str(round(v,2)) for v in vals)

def build(exps,trip,blank,out_base):
    exps.sort(key=lambda e:(e["date"] or datetime.date.min,e["type"]))
    dates=sorted({e["date"] for e in exps if e["date"]})
    chunks,cur,cur_days=[],[],[]
    for d in dates:
        di=[e for e in exps if e["date"]==d]
        if (len(cur_days)>=MAX_DAYS or len(cur)+len(di)>MAX_LINES) and cur:
            chunks.append(cur); cur,cur_days=[],[]
        cur+=di; cur_days.append(d)
    if cur: chunks.append(cur)
    und=[e for e in exps if not e["date"]]
    if und and chunks: chunks[-1]+=und
    elif und: chunks.append(und)
    outs=[]; n=len(chunks)
    for ci,items in enumerate(chunks,1):
        suf="" if n==1 else " - Part %d"%ci
        out="%s%s.xlsx"%(out_base,suf)
        _fill(items,trip,blank,out,ci,n); outs.append(out)
    return outs

def _fill(items,trip,blank,out,part,parts):
    wb=load_workbook(blank); p1=wb["PAGE 1"]; p2=wb["PAGE 2"]
    day_dates=sorted({e["date"] for e in items if e["date"]})[:MAX_DAYS]
    day_of={d:i for i,d in enumerate(day_dates)}
    ledger=[e for e in items if category_for(e)!=MILEAGE]
    for i,e in enumerate(ledger,1): e["ref"]=i
    for e,r in zip(ledger,SEC6_ROWS):
        p2["A%d"%r]=e["ref"]; p2["B%d"%r]=round(e["amount"],2)
        if e["date"]:
            p2["C%d"%r]=datetime.datetime(e["date"].year,e["date"].month,e["date"].day)
            p2["C%d"%r].number_format="m/d/yyyy"
        p2["D%d"%r]=e["type"]; p2["E%d"%r]=e["attendees"]
        p2["F%d"%r]=e["party"]; p2["G%d"%r]=e["purpose"]
    for d,di in day_of.items():
        amt,_=DAY_COLS[di]
        p1["%s5"%amt]=datetime.datetime(d.year,d.month,d.day)
        p1["%s5"%amt].number_format="m/d/yyyy"
        cities=[e["city"] for e in items if e["date"]==d and e["city"]]
        if cities: p1["%s6"%amt]=max(set(cities),key=cities.count)
    grid={}; miles={}
    for e in items:
        if e["date"] is None: continue
        di=day_of[e["date"]]; cat=category_for(e)
        if cat==MILEAGE:
            miles.setdefault(di,[]).append(float(e.get("miles") or e["amount"])); continue
        grid.setdefault((ROW[cat],di),[]).append((e["amount"],e["ref"]))
    for (row,di),lst in grid.items():
        amt,ref=DAY_COLS[di]
        p1["%s%d"%(amt,row)]=fmt_amt([a for a,_ in lst])
        refs=[r for _,r in lst]
        p1["%s%d"%(ref,row)]=refs[0] if len(refs)==1 else "/".join(map(str,refs))
    for di,ms in miles.items():
        amt,_=DAY_COLS[di]; p1["%s35"%amt]=sum(ms)
    if MILEAGE_RATES and miles:
        used=[]
        for d,di in day_of.items():
            amt,_=DAY_COLS[di]; r=rate_for(d)
            p1["%s22"%amt]="=%s35*%s"%(amt,r)
            if di in miles and r not in used: used.append(r)
        if used:
            p1["B22"]="MILEAGE PAYMENT %s CENTS/MILE (IRS)"%"/".join(cents(r) for r in used)
    nr=24
    for e in items:
        if "ref" in e and norm(e["receipt"]).upper().startswith("N") and nr<=36:  # mileage has no ref/receipt
            p2["A%d"%nr]=e["ref"]; p2["B%d"%nr]="Receipt not available - See bank statement"; nr+=1
    _tidy_page2(p2,len(ledger),nr)
    if trip.get("employee name"): p1["G2"]=trip["employee name"]
    purpose=trip.get("trip purpose") or trip.get("business purpose")
    if purpose: p1["A38"]=str(purpose)+(("\n(Part %d of %d)"%(part,parts)) if parts>1 else "")
    elif parts>1: p1["A38"]="(Part %d of %d)"%(part,parts)
    if trip.get("business days") is not None: p1["C46"]=trip["business days"]
    if trip.get("personal days") is not None: p1["G46"]=trip["personal days"]
    wb.save(out)

def _tidy_page2(p2,nlines,sec7_end):
    """Uniform 10pt Arial in Section 6/7 data rows; wrap long text and size rows to fit."""
    import math
    from copy import copy
    from openpyxl.styles import Font, Alignment
    def setf(c,wrap=False,h="center"):
        f=c.font; c.font=Font(name="Arial",sz=10,b=f.b,i=f.i,color=copy(f.color) if f.color else None)
        c.alignment=Alignment(horizontal=("left" if wrap else h),vertical="center",wrap_text=wrap)
    for r in SEC6_ROWS[:max(nlines,0)]:
        lines=1
        for col in "ABCDEFG":
            c=p2["%s%d"%(col,r)]; wrap=col in "DEG"; setf(c,wrap)
            if wrap and c.value:
                per=max(int((p2.column_dimensions[col].width or 10)*1.05),8)
                lines=max(lines,math.ceil(len(str(c.value))/per))
        p2.row_dimensions[r].height=max(19.5,lines*12.75+4)
    for r in range(24,sec7_end):
        setf(p2["A%d"%r]); setf(p2["B%d"%r],h="left")

if __name__=="__main__":
    args=sys.argv[1:]
    if "--mileage-rates" in args:
        i=args.index("--mileage-rates"); MILEAGE_RATES[:]=parse_rates(args[i+1]); del args[i:i+2]
    intake,blank,out_base=args[0],args[1],args[2]
    e,t=read_intake(intake)
    cc=[x for x in e if "company" in x["paid"].lower()]
    e=[x for x in e if x not in cc]
    if cc:
        print("%d company-card row(s) left OFF the T&E form (they belong on the card statement):"%len(cc))
        for x in cc: print("   %s  %s  $%.2f"%(x["date"],x["type"],x["amount"]))
    missing=[k for k in ("employee name","business days","trip purpose") if t.get(k) in (None,"")]
    if missing: print("*** WARNING: Trip sheet is missing %s - the form will print without it ***"%", ".join(missing))
    outs=build(e,t,blank,out_base)
    print("Wrote:"); [print("  ",o) for o in outs]
