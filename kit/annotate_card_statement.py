#!/usr/bin/env python3
"""Pacificor company-card (Wells Fargo commercial card) statement annotator.

Company-card charges do NOT go on the T&E form. The cardholder downloads the Wells Fargo
statement PDF; on the grey line under each charge we type "Business - ..." or
"Personal - ...", type the receipt amount on the Receipt line, and leave Approved and the
signature lines blank for the approver.

Step 1  parse:  python annotate_card_statement.py parse STATEMENT.pdf "Card Intake.xlsx"
        -> reads every transaction (line #, dates, merchant, location, amount, WF GL code)
           into an intake sheet with blank columns to fill:
           Business/Personal, Description, Receipt Amount, Receipt File
Step 2  (Claude + employee fill the intake: label every line, match receipts)
Step 3  fill:   python annotate_card_statement.py fill STATEMENT.pdf "Card Intake.xlsx" OUT_BASE
        -> OUT_BASE.pdf                       statement with typed notes + receipt amounts
        -> OUT_BASE - Personal Summary.pdf    only if any line is Personal (amount owed back)
        Prints a check list: unlabeled lines, missing receipts, receipt != charge amount.
"""
import sys, io, re, datetime
import pdfplumber
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from reportlab.pdfbase.pdfmetrics import stringWidth
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill

FONT = "Helvetica"; NOTE_SIZE = 8.5; RCPT_SIZE = 9
COLS = ["Line", "Trans Date", "Post Date", "Merchant", "Location", "Amount", "WF GL Code",
        "Business/Personal", "Description", "Receipt Amount", "Receipt File", "Notes"]

def near(a, b, tol=3.0): return abs(a - b) <= tol

def money(s): return float(s.replace(",", "").replace("$", ""))

def parse(pdf_path):
    """Return (header dict, list of transactions with page geometry)."""
    hdr = {}; txns = []
    with pdfplumber.open(pdf_path) as pdf:
        for pno, page in enumerate(pdf.pages):
            words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
            text = page.extract_text() or ""
            if pno == 0:
                m = re.search(r"Name\s+(.+?)\s+Company\s+(.+)", text)
                if m: hdr["name"], hdr["company"] = m.group(1).strip(), m.group(2).strip()
                m = re.search(r"Account #\s+\S*?(\d{4})\b", text)
                if m: hdr["last4"] = m.group(1)
                m = re.search(r"Reporting Period\s*:?\s*(\d+/\d+/\d{4})\s*-\s*(\d+/\d+/\d{4})", text)
                if m: hdr["period"] = (m.group(1), m.group(2))
            m = re.search(r"Total:\s*([\d,]+\.\d\d)", text)
            if m: hdr["total"] = money(m.group(1))
            hlines = [l for l in page.lines if abs(l["top"] - l["bottom"]) < 1]
            # transaction rows: a bare integer at the far left followed by a date
            rows = {}
            for w in words: rows.setdefault(round(w["top"], 0), []).append(w)
            starts = []
            for top, ws in sorted(rows.items()):
                ws.sort(key=lambda w: w["x0"])
                if len(ws) >= 3 and ws[0]["x0"] < 36 and ws[0]["text"].isdigit() \
                        and re.match(r"\d+/\d+/\d{4}$", ws[1]["text"]):
                    starts.append((top, ws))
            for i, (top, ws) in enumerate(starts):
                nxt = starts[i + 1][0] if i + 1 < len(starts) else page.height
                block = [w for w in words if top - 1 <= w["top"] < nxt - 1]
                merch = " ".join(w["text"] for w in ws if 130 < w["x0"] < 330)
                amt = [w["text"] for w in ws if w["x0"] > 770]
                loc = " ".join(w["text"] for w in block if 130 < w["x0"] < 330 and 5 < w["top"] - top < 14)
                gl = re.search(r"General Ledger Code:\s*(\d+)",
                               " ".join(w["text"] for w in block if w["x0"] > 330 and w["x0"] < 590))
                # geometry: receipt blank line (x~710-770) and grey description line (x~36-331)
                rcpt = [l for l in hlines if near(l["x0"], 710.7, 6) and near(l["x1"], 770.2, 6)
                        and top < l["top"] < top + 35]
                # grey line is drawn in segments: join segments sharing a y; it spans ~36-331
                # and (unlike the row separator) has nothing to its right or left of x=30
                byy = {}
                for l in hlines:
                    if top + 35 < l["top"] < nxt + 2: byy.setdefault(round(l["top"], 1), []).append(l)
                desc = []
                for yy, segs in sorted(byy.items()):
                    x0 = min(l["x0"] for l in segs); x1 = max(l["x1"] for l in segs)
                    if 30 < x0 < 60 and near(x1, 330.9, 8):
                        desc.append({"x0": x0, "x1": x1, "top": yy})
                txns.append({"line": int(ws[0]["text"]), "trans": ws[1]["text"], "post": ws[2]["text"],
                    "merchant": merch, "location": loc, "amount": money(amt[0]) if amt else None,
                    "gl": gl.group(1) if gl else "", "page": pno, "page_h": page.height,
                    "rcpt": (rcpt[0]["x0"], rcpt[0]["x1"], rcpt[0]["top"]) if rcpt else None,
                    "desc": (desc[0]["x0"], desc[0]["x1"], desc[0]["top"]) if desc else None,
                    "purchase_top": top + 22})
    return hdr, txns

def cmd_parse(pdf_path, out_xlsx):
    hdr, txns = parse(pdf_path)
    wb = Workbook(); ws = wb.active; ws.title = "Charges"
    ws.append(["Company card statement: %s  card ...%s  %s - %s" % (hdr.get("name", "?"),
               hdr.get("last4", "?"), *(hdr.get("period") or ("?", "?")))])
    ws.append(COLS)
    for c in ws[2]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
    for t in txns:
        ws.append([t["line"], t["trans"], t["post"], t["merchant"], t["location"], t["amount"],
                   t["gl"], "", "", "", "", ""])
    for col, w in zip("ABCDEFGHIJKL", [6, 11, 11, 30, 22, 11, 11, 16, 55, 14, 30, 30]):
        ws.column_dimensions[col].width = w
    info = wb.create_sheet("Statement")
    for k in ("name", "company", "last4", "total"):
        info.append([k, hdr.get(k)])
    info.append(["period", " - ".join(hdr.get("period") or [])])
    wb.save(out_xlsx)
    tot = round(sum(t["amount"] or 0 for t in txns), 2)
    print("Parsed %d charges, sum $%.2f (statement total $%s) -> %s" % (len(txns), tot, hdr.get("total"), out_xlsx))
    if hdr.get("total") is not None and abs(tot - hdr["total"]) > 0.005:
        print("*** WARNING: parsed charges do not add up to the statement total. Check the parse. ***")
    missing = [t["line"] for t in txns if not t["rcpt"] or not t["desc"]]
    if missing: print("*** WARNING: could not locate the write-in lines for line(s) %s ***" % missing)

def read_intake(path):
    ws = load_workbook(path, data_only=True)["Charges"]
    hdr_row = next(r for r in range(1, 6) if str(ws.cell(r, 1).value).strip().lower() == "line")
    idx = {str(c.value).strip(): i for i, c in enumerate(ws[hdr_row]) if c.value}
    out = {}
    for row in ws.iter_rows(min_row=hdr_row + 1, values_only=True):
        if row[idx["Line"]] in (None, ""): continue
        g = lambda k: row[idx[k]] if k in idx else None
        out[int(row[idx["Line"]])] = {"bp": str(g("Business/Personal") or "").strip(),
            "desc": str(g("Description") or "").strip(), "rcpt": g("Receipt Amount"),
            "file": str(g("Receipt File") or "").strip()}
    return out

def wrap(text, width, size):
    words = text.split(); lines = []; cur = ""
    for w in words:
        t = (cur + " " + w).strip()
        if stringWidth(t, FONT, size) <= width: cur = t
        else: lines.append(cur); cur = w
    if cur: lines.append(cur)
    return lines

def cmd_fill(pdf_path, intake, out_base):
    hdr, txns = parse(pdf_path); notes = read_intake(intake)
    reader = PdfReader(pdf_path); writer = PdfWriter()
    overlays = {}
    problems = {"unlabeled": [], "no_receipt": [], "mismatch": [], "no_geometry": []}
    personal = []
    for t in txns:
        n = notes.get(t["line"], {}); bp = n.get("bp", "")
        if bp.lower().startswith("b"): label = "Business"
        elif bp.lower().startswith("p"): label = "Personal"; personal.append((t, n))
        else: problems["unlabeled"].append(t["line"]); label = ""
        rc = n.get("rcpt")
        if rc in (None, ""):
            if label == "Business": problems["no_receipt"].append(t["line"])
        elif t["amount"] is not None and abs(float(rc) - t["amount"]) > 0.005:
            problems["mismatch"].append((t["line"], float(rc), t["amount"]))
        if not t["desc"] or not t["rcpt"]:
            problems["no_geometry"].append(t["line"]); continue
        c = overlays.setdefault(t["page"], [])
        H = t["page_h"]
        if label:
            text = label + (" - " + n["desc"] if n.get("desc") else "")
            x0, x1, ltop = t["desc"]
            lines = wrap(text, (x1 - x0) - 4, NOTE_SIZE)[:3]
            y = H - ltop + 3 + (len(lines) - 1) * (NOTE_SIZE + 1.5)   # baseline just above grey line
            for ln in lines:
                c.append(("txt", x0 + 2, y, ln, NOTE_SIZE, label == "Personal")); y -= NOTE_SIZE + 1.5
        if rc not in (None, ""):
            x0, x1, ltop = t["rcpt"]
            s = "{:,.2f}".format(float(rc))
            c.append(("rtxt", x1 - 2, H - ltop + 2.5, s, RCPT_SIZE, False))
    for pno, page in enumerate(reader.pages):
        if pno in overlays:
            w = float(page.mediabox.width); h = float(page.mediabox.height)
            buf = io.BytesIO(); cv = canvas.Canvas(buf, pagesize=(w, h))
            for kind, x, y, s, size, red in overlays[pno]:
                cv.setFont(FONT + ("-Bold" if red else ""), size)
                cv.setFillColorRGB(0.6, 0, 0) if red else cv.setFillColorRGB(0, 0, 0.45)
                (cv.drawRightString if kind == "rtxt" else cv.drawString)(x, y, s)
            cv.save(); buf.seek(0)
            page.merge_page(PdfReader(buf).pages[0])
        writer.add_page(page)
    out_pdf = out_base + ".pdf"
    with open(out_pdf, "wb") as f: writer.write(f)
    print("Wrote", out_pdf)
    if personal:
        summ = out_base + " - Personal Summary.pdf"; personal_summary(hdr, personal, summ)
        print("Wrote", summ, "- personal total $%.2f" % sum(t["amount"] for t, _ in personal))
    tot = sum(t["amount"] or 0 for t in txns)
    bus = tot - sum(t["amount"] for t, _ in personal)
    print("Statement $%.2f = Business $%.2f + Personal $%.2f" % (tot, bus, tot - bus))
    for k, v in problems.items():
        if v: print("*** %s: %s" % (k.upper().replace("_", " "), v))
    return problems

def personal_summary(hdr, personal, path):
    cv = canvas.Canvas(path, pagesize=letter); W, H = letter; y = H - 60
    cv.setFont("Helvetica-Bold", 15); cv.drawString(50, y, "Company Card - Personal Charges to Repay"); y -= 24
    cv.setFont("Helvetica", 10)
    per = hdr.get("period") or ("", "")
    for s in ("Cardholder: %s" % hdr.get("name", ""), "Card ending: %s" % hdr.get("last4", ""),
              "Company: %s" % hdr.get("company", ""), "Statement period: %s - %s" % per):
        cv.drawString(50, y, s); y -= 14
    y -= 10; cv.setFont("Helvetica-Bold", 10)
    for x, s in ((50, "Line"), (85, "Date"), (150, "Merchant"), (330, "Description"), (560, "Amount")):
        (cv.drawRightString if s == "Amount" else cv.drawString)(x, y, s)
    y -= 4; cv.line(50, y, 562, y); y -= 14; cv.setFont("Helvetica", 9.5)
    total = 0
    for t, n in personal:
        cv.drawString(50, y, str(t["line"])); cv.drawString(85, y, t["trans"])
        cv.drawString(150, y, t["merchant"][:32])
        d = wrap(n.get("desc") or "", 220, 9.5) or [""]
        cv.drawString(330, y, d[0]); cv.drawRightString(560, y, "${:,.2f}".format(t["amount"]))
        for extra in d[1:3]: y -= 12; cv.drawString(330, y, extra)
        total += t["amount"]; y -= 16
        if y < 90: cv.showPage(); y = H - 60; cv.setFont("Helvetica", 9.5)
    cv.line(50, y + 8, 562, y + 8); cv.setFont("Helvetica-Bold", 11)
    cv.drawString(50, y - 6, "Total owed to company"); cv.drawRightString(560, y - 6, "${:,.2f}".format(total))
    y -= 50; cv.setFont("Helvetica", 9.5)
    cv.drawString(50, y, "Employee signature: ________________________   Date: __________")
    cv.save()

if __name__ == "__main__":
    a = sys.argv[1:]
    if not a or a[0] not in ("parse", "fill"): print(__doc__); sys.exit(1)
    if a[0] == "parse": cmd_parse(a[1], a[2])
    else: cmd_fill(a[1], a[2], a[3])
