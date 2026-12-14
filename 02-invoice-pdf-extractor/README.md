# Invoice PDFs → one checked spreadsheet

This script pulls header fields and line items out of PDF invoices into Excel, then checks the math, so a person only has to look at the exceptions.

![cover](../images/p2_cover.png)

## The problem

Supplier invoices arrive as PDFs in different layouts. Someone retypes the invoice number, date, vendor and totals into a spreadsheet. That is slow, and a wrong total can be paid without anyone noticing.

## What the script does

1. **Reads every PDF in a folder** with pdfplumber. It handles two layouts (`Invoice No:` and `INVOICE #`) and normalises both date formats.
2. **Extracts** the invoice number, date, vendor, subtotal, tax, total and every line item (item, qty, unit price, amount).
3. **Checks the math with Excel formulas:**
   - Do the line items add up to the subtotal?
   - Does subtotal + tax equal the total?
   - Does qty × unit price equal the amount on every line?
4. **Flags exceptions.** Anything that fails is marked **REVIEW** in red with a plain-English reason, for example *"Total is 15.00 more than subtotal + tax (490.27 vs 505.27)"*.

| Sheet | Contents |
|---|---|
| Summary | 4 KPIs and the short list of invoices to check before payment |
| Invoices | One row per invoice, with formula checks and a status |
| Line items | Every extracted line, with its own qty × price check |

## Demo result

The demo uses 6 fictional invoices in `sample_invoices/`.

| | |
|---|---|
| Invoices extracted | 6 of 6, across 2 layouts |
| Line items | 18 |
| Flagged | 1 (`invoice_005.pdf`, total 15.00 too high) |
| Invoice value | $2,842.55 |
| Formula check | 46 formulas recalculated, 0 errors |

## Run it

```bash
python make_samples.py sample_invoices          # creates the demo PDFs
python extract_invoices.py sample_invoices invoices.xlsx
```

It needs Python 3.10 or later, pandas, pdfplumber and xlsxwriter, plus reportlab for the sample generator.

## Adapting it for a client

- **New layouts:** add patterns for each vendor layout in `PATTERNS`.
- **Scanned or unusual layouts:** send only the flagged files through an AI extraction step (Claude API). That keeps cost low, and every AI result still goes through the same math checks.
- **Delivery:** the client gets the script, a short guide, and one run on their real invoices that we check together.
