"""Extract key fields from invoice PDFs into one Excel file, with checks.

Usage: python extract_invoices.py <pdf_folder> <output.xlsx>
Rule-based extraction; rows that fail a check are flagged for human review
(in client projects an LLM step can be added for layouts the rules don't cover).
"""
import re, sys
from datetime import datetime
from pathlib import Path
import pandas as pd
import pdfplumber

PATTERNS = {
    "invoice_no": [r"Invoice No:\s*(\S+)", r"INVOICE\s*#\s*(\S+)"],
    "date": [r"Invoice Date:\s*([\d\-/]+)", r"Date:\s*([\d\-/]+)"],
    "vendor": [r"^From:\s*(.+)$", r"^\s*([A-Z][\w .,&]+(?:Ltd\.|Inc\.|Co\.))\s*$"],
    "subtotal": [r"Subtotal:\s*([\d,]+\.\d{2})"],
    "tax": [r"Tax[^:]*:\s*([\d,]+\.\d{2})"],
    "total": [r"Total Due:\s*(?:USD\s*)?([\d,]+\.\d{2})"],
}
LINE = re.compile(r"^(?P<item>[A-Za-z][A-Za-z0-9 \-]*?)\s+(?P<qty>\d+)\s+(?P<price>\d+\.\d{2})\s+(?P<amount>\d+\.\d{2})$")

def first(text, pats):
    for p in pats:
        m = re.search(p, text, re.MULTILINE)
        if m:
            return m.group(1).strip()
    return None

def num(s):
    return float(s.replace(",", "")) if s else None

def norm_date(s):
    for fmt in ("%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except (TypeError, ValueError):
            pass
    return None

def parse(pdf):
    with pdfplumber.open(pdf) as doc:
        text = "\n".join(p.extract_text() or "" for p in doc.pages)
    rec = {k: first(text, v) for k, v in PATTERNS.items()}
    for k in ("subtotal", "tax", "total"):
        rec[k] = num(rec[k])
    rec["date"] = norm_date(rec["date"])
    lines = [m.groupdict() for m in map(LINE.match, text.splitlines()) if m]
    issues = [f"missing {k}" for k, v in rec.items() if v is None]
    line_sum = round(sum(float(l["amount"]) for l in lines), 2)
    if rec["subtotal"] is not None and abs(line_sum - rec["subtotal"]) > 0.01:
        issues.append(f"Line items add up to {line_sum:,.2f}, subtotal says {rec['subtotal']:,.2f}")
    if None not in (rec["subtotal"], rec["tax"], rec["total"]) and abs(rec["subtotal"] + rec["tax"] - rec["total"]) > 0.01:
        diff = rec["total"] - rec["subtotal"] - rec["tax"]
        issues.append(f"Total is {abs(diff):,.2f} {'more' if diff > 0 else 'less'} than subtotal + tax ({rec['subtotal']+rec['tax']:,.2f} vs {rec['total']:,.2f})")
    rec.update(file=Path(pdf).name, line_items=len(lines), status="REVIEW" if issues else "OK", issues="; ".join(issues))
    return rec, [dict(l, file=Path(pdf).name) for l in lines]

ACCENT, INK, MUTED, LINE_C, PANEL, BAD, BAD_BG = "#2563EB", "#111827", "#6B7280", "#E5E7EB", "#F9FAFB", "#B91C1C", "#FEE2E2"

def write(recs, lines, out):
    n, m = len(recs), len(lines)
    with pd.ExcelWriter(out, engine="xlsxwriter") as xw:
        wb = xw.book
        base = {"font_name": "Arial", "font_size": 10, "font_color": INK}
        F = lambda **k: wb.add_format({**base, **k})
        title, sub = F(font_size=18, bold=True), F(font_color=MUTED)
        head = F(bold=True, font_color="#FFFFFF", bg_color=INK, valign="vcenter")
        headr = F(bold=True, font_color="#FFFFFF", bg_color=INK, align="right", valign="vcenter")
        txt = F(bottom=1, bottom_color=LINE_C)
        ctr = F(bottom=1, bottom_color=LINE_C, align="center")
        usd = F(num_format="#,##0.00;(#,##0.00);-", bottom=1, bottom_color=LINE_C)
        dt = F(num_format="yyyy-mm-dd", bottom=1, bottom_color=LINE_C, align="left")
        kl, kv = F(font_color=MUTED, bg_color=PANEL), F(font_size=18, bold=True, bg_color=PANEL, align="left")
        ka = F(font_size=18, bold=True, bg_color=PANEL, align="left", font_color=ACCENT, num_format="$#,##0.00")
        kb = F(font_size=18, bold=True, bg_color=PANEL, align="left", font_color=BAD)
        note = F(font_size=9, font_color=MUTED, italic=True)
        bad = wb.add_format({"font_color": BAD, "bg_color": BAD_BG, "bold": True})
        ok = wb.add_format({"font_color": "#047857"})

        sm, iv, li = wb.add_worksheet("Summary"), wb.add_worksheet("Invoices"), wb.add_worksheet("Line items")
        for w in (sm, iv, li):
            w.hide_gridlines(2); w.set_landscape(); w.fit_to_pages(1, 0)

        # Line items: every extracted row, with its own qty x price check
        lh = ["File", "Item", "Qty", "Unit price (USD)", "Amount (USD)", "Qty x price"]
        for c, h in enumerate(lh): li.write(0, c, h, headr if c >= 2 else head)
        for i, l in enumerate(lines, start=1):
            q, pr, a = int(l["qty"]), float(l["price"]), float(l["amount"])
            li.write(i, 0, l["file"], txt); li.write(i, 1, l["item"], txt)
            li.write_number(i, 2, q, F(bottom=1, bottom_color=LINE_C))
            li.write_number(i, 3, pr, usd); li.write_number(i, 4, a, usd)
            li.write_formula(i, 5, f"=IF(ROUND(C{i+1}*D{i+1}-E{i+1},2)=0,\"OK\",\"MISMATCH\")", ctr, "OK" if abs(q*pr-a) < 0.01 else "MISMATCH")
        li.conditional_format(1, 5, max(m, 1), 5, {"type": "cell", "criteria": "==", "value": '"MISMATCH"', "format": bad})
        li.set_column("A:A", 18); li.set_column("B:B", 22); li.set_column("C:C", 8); li.set_column("D:F", 16); li.freeze_panes(1, 0)

        # Invoices: header fields plus formula checks against the line items
        ih = ["File", "Invoice no.", "Date", "Vendor", "Subtotal", "Tax", "Total", "Lines", "Sum of lines", "Difference", "Status", "What to check"]
        for c, h in enumerate(ih): iv.write(0, c, h, headr if 4 <= c <= 9 else head)
        for i, r in enumerate(recs, start=1):
            R = i + 1
            iv.write(i, 0, r["file"], txt); iv.write(i, 1, r["invoice_no"] or "", txt)
            if r["date"]: iv.write_datetime(i, 2, datetime.combine(r["date"], datetime.min.time()), dt)
            else: iv.write(i, 2, "", dt)
            iv.write(i, 3, r["vendor"] or "", txt)
            for c, k in ((4, "subtotal"), (5, "tax"), (6, "total")):
                iv.write(i, c, r[k] if r[k] is not None else "", usd)
            iv.write_formula(i, 7, f"=COUNTIF('Line items'!$A$2:$A${m+1},A{R})", F(bottom=1, bottom_color=LINE_C), r["line_items"])
            iv.write_formula(i, 8, f"=SUMIFS('Line items'!$E$2:$E${m+1},'Line items'!$A$2:$A${m+1},A{R})", usd)
            iv.write_formula(i, 9, f"=ROUND(E{R}+F{R}-G{R},2)", usd)
            iv.write_formula(i, 10, f"=IF(AND(ROUND(I{R}-E{R},2)=0,J{R}=0),\"OK\",\"REVIEW\")", ctr, r["status"])
            iv.write(i, 11, r["issues"] or "", F(bottom=1, bottom_color=LINE_C, font_color=BAD if r["issues"] else MUTED))
        iv.conditional_format(1, 10, n, 10, {"type": "cell", "criteria": "==", "value": '"REVIEW"', "format": bad})
        iv.conditional_format(1, 10, n, 10, {"type": "cell", "criteria": "==", "value": '"OK"', "format": ok})
        iv.set_column("A:A", 18); iv.set_column("B:C", 12); iv.set_column("D:D", 22); iv.set_column("E:G", 12)
        iv.set_column("H:H", 7); iv.set_column("I:J", 14); iv.set_column("K:K", 9); iv.set_column("L:L", 44); iv.freeze_panes(1, 1)

        # Summary
        sm.activate(); sm.set_column("A:A", 2); sm.set_column("B:E", 19)
        sm.write("B2", "Invoice extraction report", title)
        sm.write("B3", f"{n} PDF invoices read · 2 layouts · amounts in USD", sub)
        K = [("Invoices read", f"=COUNTA(Invoices!$A$2:$A${n+1})", kv),
             ("Line items", f"=COUNTA('Line items'!$A$2:$A${m+1})", kv),
             ("Need review", f"=COUNTIF(Invoices!$K$2:$K${n+1},\"REVIEW\")", kb),
             ("Invoice value", f"=SUM(Invoices!$G$2:$G${n+1})", ka)]
        for c, (lab, f, fmt) in enumerate(K):
            sm.write(4, 1 + c, lab, kl); sm.write_formula(5, 1 + c, f, fmt)
        sm.set_row(5, 30)
        sm.write("B8", "Invoices to check before payment", F(bold=True, font_size=12))
        for c, h in enumerate(["File", "Invoice no.", "Total (USD)", "Why"]): sm.write(8, 1 + c, h, headr if c == 2 else (F(bold=True, font_color="#FFFFFF", bg_color=INK, indent=1) if c == 3 else head))
        flagged = [r for r in recs if r["status"] == "REVIEW"] or [{"file": "none", "invoice_no": "", "total": None, "issues": "all invoices passed"}]
        for k, r in enumerate(flagged, start=9):
            sm.set_row(k, 30)
            sm.write(k, 1, r["file"], F(bottom=1, bottom_color=LINE_C, valign="top")); sm.write(k, 2, r["invoice_no"], F(bottom=1, bottom_color=LINE_C, valign="top"))
            sm.write(k, 3, r["total"] if r["total"] is not None else "", F(num_format="#,##0.00", bottom=1, bottom_color=LINE_C, valign="top")); sm.write(k, 4, r["issues"], F(bottom=1, bottom_color=LINE_C, font_color=BAD, indent=1, text_wrap=True, valign="top"))
        sm.set_column("E:E", 40)
        sm.write(10 + len(flagged), 1, "Checks are formulas: line items must add up to the subtotal,", note)
        sm.write(11 + len(flagged), 1, "and subtotal + tax must equal the total.", note)

if __name__ == "__main__":
    src, out = sys.argv[1], sys.argv[2]
    recs, lines = [], []
    for pdf in sorted(Path(src).glob("*.pdf")):
        r, ls = parse(pdf); recs.append(r); lines += ls
    write(recs, lines, out)
    inv = pd.DataFrame(recs)
    print(inv[["file", "invoice_no", "vendor", "total", "status", "issues"]].to_string(index=False))
    print(f"invoices: {len(recs)}, line items: {len(lines)}, flagged: {(inv.status == 'REVIEW').sum()}")
