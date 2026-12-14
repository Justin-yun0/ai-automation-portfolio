# Messy sales files → one clean Excel report

Merges every Excel and CSV file in a folder into one formatted report, and lists every row it had to drop, with its file and row number.

![cover](../images/p1_cover.png)

## The problem

Each month a team gets sales files from different people:

| File | What's wrong with it |
|---|---|
| `sales_2026_09.xlsx` | English headers (`Date`, `Sales Rep`, `Unit Price`) |
| `매출_10월.xlsx` | Korean headers, dates like `2026.10.03`, prices typed as text (`54,000원`), lower-case product names, 3 rows pasted twice |
| `nov_export.csv` | Different names again (`order_date`, `item`, `price`), a blank row mid-file, a quantity written as `n/a` |

Merging these by hand takes hours, and afterwards nobody can say which rows were dropped or why.

## What the script does

1. **Maps column names.** English or Korean header names are matched to one schema (`SYNONYMS` in `merge_report.py`).
2. **Cleans values.** Text prices become numbers, mixed date formats become real dates, and names are trimmed and title-cased.
3. **Removes bad rows openly.** Unreadable rows and exact duplicates are taken out, and each one goes on the **Issues** sheet with its file, row and reason.
4. **Builds the report in Excel.**

| Sheet | Contents |
|---|---|
| Summary | 4 KPIs, monthly totals with share, and a chart whose title states the finding |
| By rep | A rep × month grid with row and column totals |
| By product | Quantity, sales and share for each product |
| Clean data | One Excel table of every kept row, with its source file and row |
| Issues | Every excluded row and the reason it was excluded |

**Every figure is a live Excel formula** (`SUMIFS`, `COUNTIF`) over the Clean data sheet. No totals are pasted in, so if someone fixes a row by hand, the whole report updates.

## Demo result

These results come from the fictional sample data in `sample_input/`.

| | |
|---|---|
| Rows read | 79 from 3 files |
| Clean rows | 74 |
| Logged in Issues | 4 (1 unreadable quantity, 3 duplicates) |
| Total sales | 59,783,000 KRW (October strongest at 29.9M) |
| Formula check | 119 formulas recalculated, 0 errors |

## Run it

```bash
python make_samples.py sample_input            # creates the messy demo files
python merge_report.py sample_input report.xlsx
```

Requires Python 3.10+, pandas, openpyxl and xlsxwriter. The script prints a one-line check: `rows in: 79, clean rows: 74, issues logged: 4, total sales: 59,783,000`.

## Adapting it for a client

- **Column names:** add the client's column names to `SYNONYMS`.
- **Views:** add the summary views they actually read, such as by region or by customer.
- **Scheduling:** run it on a schedule with Windows Task Scheduler, cron, or an n8n workflow that watches a shared folder.
- **Delivery:** the client gets the script, a short guide, and one run on their real files that we check together.
