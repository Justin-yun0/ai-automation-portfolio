# AI Automation Portfolio

Yun K. · AI automation engineer, Korea. I turn repetitive Excel, CSV, PDF and email work into small Python tools and n8n workflows that are checked, documented and easy to hand over.

All projects below run on fictional sample data, so you can clone the repo and reproduce the results yourself.

## 1. Messy sales files → one clean Excel report

[`01-excel-merge-report`](01-excel-merge-report/)

![Sales report cover](images/p1_cover.png)

Merges every Excel and CSV file in a folder into one formatted report, even when the files use different column names (English or Korean), text prices and mixed date formats. Every figure in the report is a live Excel formula, and every dropped row is listed on an Issues sheet with its file, row and reason.

- **Demo run:** 79 rows from 3 files → 74 clean rows, 4 issues logged
- **Total sales:** 59,783,000 KRW
- **Checks:** 119 formulas recalculated, 0 errors

```bash
cd 01-excel-merge-report
python make_samples.py sample_input
python merge_report.py sample_input report.xlsx
```

## 2. Invoice PDFs → one checked spreadsheet

[`02-invoice-pdf-extractor`](02-invoice-pdf-extractor/)

![Invoice extractor cover](images/p2_cover.png)

Pulls the invoice number, date, vendor, totals and every line item out of PDF invoices in two layouts, then checks the math with Excel formulas. Anything that doesn't add up is marked REVIEW with a plain-English reason, so a person only checks the exceptions.

- **Demo run:** 6 of 6 invoices and 18 line items extracted
- **Flagged:** 1 invoice whose total was 15.00 too high
- **Checks:** 46 formulas recalculated, 0 errors

```bash
cd 02-invoice-pdf-extractor
python make_samples.py sample_invoices
python extract_invoices.py sample_invoices invoices.xlsx
```

## 3. AI inbox triage with n8n + Claude

[`03-n8n-ai-workflow`](03-n8n-ai-workflow/)

![n8n inbox triage cover](images/p3_cover.png)

An importable n8n workflow: Claude reads each incoming email and returns strict JSON (type, priority, summary, amounts, dates, next step), the answer is validated, every email becomes a Google Sheets row, and only urgent, unclear or failed ones go to Slack. AI calls are retried 3 times and a failure is still logged, so no email is lost.

- **Demo run:** 8 of 8 n8n executions succeeded, 8 rows logged (6 OK, 1 REVIEW, 1 ERROR)
- **Alerts:** 4 Slack messages, only for emails that need a person
- **Honest setup:** run in a real n8n 2.49.9 instance with local stand-ins for the Claude, Sheets and Slack APIs (no keys used); see the folder README

## Requirements

Python 3.10 or later. Project 3 also needs n8n 2.x.

```bash
pip install -r requirements.txt
```

## Working with me

Each tool is a starting point. For a client I adapt the column names, invoice layouts or AI prompts to their real data, add the views they actually read, and hand over the script with a short guide and one checked run on their data.

## License

MIT. See [LICENSE](LICENSE).
