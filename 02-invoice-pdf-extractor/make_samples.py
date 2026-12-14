"""Create fictional invoice PDFs in two layouts for the demo."""
import random, sys
from pathlib import Path
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

out = Path(sys.argv[1] if len(sys.argv) > 1 else "sample_invoices"); out.mkdir(parents=True, exist_ok=True)
random.seed(3)
vendors = ["Northwind Supplies Ltd.", "Blue River Parts Inc.", "Acme Office Co."]
items = [("Printer paper A4", 6.5), ("Toner cartridge", 48.0), ("USB-C cable", 9.9), ("Desk lamp", 32.0), ("Notebook pack", 12.0)]

def invoice(i, layout, wrong_total=False):
    c = canvas.Canvas(str(out / f"invoice_{i:03d}.pdf"), pagesize=A4)
    vendor = random.choice(vendors); y = 800
    lines = random.sample(items, random.randint(2, 4))
    lines = [(n, random.randint(1, 10), p) for n, p in lines]
    sub = sum(q * p for _, q, p in lines); tax = round(sub * 0.1, 2); total = round(sub + tax, 2)
    if wrong_total: total += 15
    if layout == 1:
        c.setFont("Helvetica-Bold", 16); c.drawString(50, y, vendor); y -= 30
        c.setFont("Helvetica", 11)
        c.drawString(50, y, f"Invoice No: INV-2026-{1000+i}"); y -= 18
        c.drawString(50, y, f"Invoice Date: 2026-11-{random.randint(1,28):02d}"); y -= 30
        c.drawString(50, y, "Description            Qty    Unit Price    Amount"); y -= 18
    else:
        c.setFont("Helvetica", 11)
        c.drawString(50, y, f"INVOICE #{1000+i}"); y -= 18
        c.drawString(50, y, f"Date: 11/{random.randint(1,28):02d}/2026"); y -= 18
        c.drawString(50, y, f"From: {vendor}"); y -= 30
        c.drawString(50, y, "Item | Quantity | Price | Line Total"); y -= 18
    for n, q, p in lines:
        c.drawString(50, y, f"{n}    {q}    {p:.2f}    {q*p:.2f}"); y -= 16
    y -= 14
    c.drawString(50, y, f"Subtotal: {sub:,.2f}"); y -= 16
    c.drawString(50, y, f"Tax (10%): {tax:,.2f}"); y -= 16
    c.setFont("Helvetica-Bold", 12); c.drawString(50, y, f"Total Due: USD {total:,.2f}")
    c.save()

for i in range(1, 7):
    invoice(i, 1 if i % 2 else 2, wrong_total=(i == 5))
print("invoices written to", out)
