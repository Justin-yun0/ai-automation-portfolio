"""Merge messy sales files (xlsx/csv, Korean or English headers) into one clean report.

Usage: python merge_report.py <input_folder> <output.xlsx>
"""
import re, sys
from pathlib import Path
import pandas as pd

SYNONYMS = {
    "date": ["date", "order_date", "일자", "날짜", "주문일"],
    "rep": ["sales rep", "rep", "담당자", "영업담당"],
    "product": ["product", "item", "품목", "제품"],
    "qty": ["qty", "quantity", "수량"],
    "unit_price": ["unit price", "price", "단가"],
}

def map_columns(df):
    lookup = {s: k for k, ss in SYNONYMS.items() for s in ss}
    renamed = {c: lookup.get(str(c).strip().lower()) for c in df.columns}
    missing = set(SYNONYMS) - set(v for v in renamed.values() if v)
    if missing:
        raise ValueError(f"missing columns {sorted(missing)}")
    return df.rename(columns=renamed)[list(SYNONYMS)]

def to_number(v):
    if pd.isna(v):
        return None
    s = re.sub(r"[^\d.\-]", "", str(v))
    try:
        return float(s) if s else None
    except ValueError:
        return None

def load(folder):
    frames, log = [], []
    for f in sorted(Path(folder).iterdir()):
        if f.suffix.lower() not in (".xlsx", ".xls", ".csv"):
            continue
        raw = pd.read_csv(f) if f.suffix.lower() == ".csv" else pd.read_excel(f)
        try:
            df = map_columns(raw)
        except ValueError as e:
            log.append({"file": f.name, "row": "-", "issue": str(e)})
            continue
        df["source_file"] = f.name
        df["source_row"] = range(2, len(df) + 2)
        frames.append(df)
    return pd.concat(frames, ignore_index=True), log

def clean(df, log):
    df = df.dropna(how="all", subset=list(SYNONYMS)).copy()
    df["date"] = pd.to_datetime(df["date"].astype(str).str.replace(".", "-", regex=False), errors="coerce")
    df["qty"] = df["qty"].map(to_number)
    df["unit_price"] = df["unit_price"].map(to_number)
    df["product"] = df["product"].astype(str).str.strip().str.title()
    df["rep"] = df["rep"].astype(str).str.strip().str.title()
    bad = df[df[["date", "qty", "unit_price"]].isna().any(axis=1)]
    for _, r in bad.iterrows():
        log.append({"file": r.source_file, "row": r.source_row, "issue": "unreadable date/qty/price, excluded"})
    df = df.drop(bad.index)
    key = ["date", "rep", "product", "qty", "unit_price"]
    dups = df[df.duplicated(subset=key, keep="first")]
    for _, r in dups.iterrows():
        log.append({"file": r.source_file, "row": r.source_row, "issue": "duplicate row, excluded"})
    df = df.drop(dups.index)
    df["amount"] = df["qty"] * df["unit_price"]
    df["month"] = df["date"].dt.strftime("%Y-%m")
    return df.sort_values("date")

# ---- report styling (one accent colour, grey neutrals, Arial, formulas not pasted numbers) ----
ACCENT, INK, MUTED, LINE, PANEL = "#2563EB", "#111827", "#6B7280", "#E5E7EB", "#F9FAFB"

def write(df, log, out):
    months = sorted(df["month"].unique())
    reps = sorted(df["rep"].unique())
    products = df.groupby("product")["amount"].sum().sort_values(ascending=False).index.tolist()
    n = len(df)
    with pd.ExcelWriter(out, engine="xlsxwriter") as xw:
        wb = xw.book
        wb.set_properties({"title": "Monthly sales report", "author": "merge_report.py"})
        base = {"font_name": "Arial", "font_size": 10, "font_color": INK}
        F = lambda **k: wb.add_format({**base, **k})
        title = F(font_size=18, bold=True)
        sub = F(font_color=MUTED)
        head = F(bold=True, font_color="#FFFFFF", bg_color=INK, border=0, valign="vcenter")
        headr = F(bold=True, font_color="#FFFFFF", bg_color=INK, align="right", valign="vcenter")
        txt = F(bottom=1, bottom_color=LINE)
        num = F(num_format="#,##0;(#,##0);-", bottom=1, bottom_color=LINE)
        date = F(num_format="yyyy-mm-dd", bottom=1, bottom_color=LINE, align="left")
        tot = F(bold=True, top=2, top_color=INK)
        totn = F(bold=True, num_format="#,##0;(#,##0);-", top=2, top_color=INK)
        pct = F(num_format="0.0%", bottom=1, bottom_color=LINE)
        kpi_l = F(font_color=MUTED, bg_color=PANEL)
        kpi_v = F(font_size=18, bold=True, num_format="#,##0", bg_color=PANEL, align="left")
        kpi_a = F(font_size=18, bold=True, num_format="#,##0", font_color=ACCENT, bg_color=PANEL, align="left")
        note = F(font_size=9, font_color=MUTED, italic=True)

        # ---- Clean data: the single source every other sheet sums from ----
        ws = wb.add_worksheet("Summary"); br = wb.add_worksheet("By rep"); bp = wb.add_worksheet("By product")
        cd = wb.add_worksheet("Clean data"); iss = wb.add_worksheet("Issues")
        cols = ["Date", "Month", "Sales rep", "Product", "Qty", "Unit price (KRW)", "Amount (KRW)", "Source file", "Source row"]
        data = []
        for i, r in enumerate(df.itertuples(), start=2):
            data.append([r.date.to_pydatetime(), r.month, r.rep, r.product, r.qty, r.unit_price,
                         f"=E{i}*F{i}", r.source_file, r.source_row])
        cd.add_table(0, 0, n, len(cols) - 1, {
            "name": "Sales", "style": "Table Style Light 1",
            "columns": [{"header": c} for c in cols], "data": []})
        for c, h in enumerate(cols):
            cd.write(0, c, h, headr if c in (4, 5, 6, 8) else head)
        for i, row in enumerate(data, start=1):
            cd.write_datetime(i, 0, row[0], date)
            cd.write(i, 1, row[1], txt); cd.write(i, 2, row[2], txt); cd.write(i, 3, row[3], txt)
            cd.write_number(i, 4, row[4], num); cd.write_number(i, 5, row[5], num)
            cd.write_formula(i, 6, row[6], num, row[4] * row[5])
            cd.write(i, 7, row[7], F(bottom=1, bottom_color=LINE, indent=1)); cd.write(i, 8, row[8], txt)
        cd.set_landscape(); cd.fit_to_pages(1, 0); cd.set_column("A:A", 13); cd.set_column("B:B", 10); cd.set_column("C:D", 16); cd.set_column("E:E", 8)
        cd.set_column("F:G", 16); cd.set_column("H:H", 24, F(indent=1)); cd.set_column("I:I", 10)
        cd.freeze_panes(1, 0); cd.set_row(0, 22)
        rng = lambda col: f"'Clean data'!${col}$2:${col}${n+1}"
        AMT, MON, REP, PRD, QTY = rng("G"), rng("B"), rng("C"), rng("D"), rng("E")

        # ---- Summary ----
        ws.activate(); ws.hide_gridlines(2)
        ws.set_column("A:A", 2); ws.set_column("B:E", 19); ws.set_landscape(); ws.fit_to_pages(1, 1)
        ws.write("B2", "Monthly sales report", title)
        ws.write("B3", f"{len(set(df['source_file']))} source files merged · {months[0]} to {months[-1]} · amounts in KRW", sub)
        for c, (lab, f, fmt) in enumerate([
                ("Total sales", f"=SUM({AMT})", kpi_a),
                ("Clean rows", f"=COUNTA({MON})", kpi_v),
                ("Rows excluded", "=COUNTA(Issues!$A$2:$A$500)-COUNTIF(Issues!$A$2:$A$500,\"-\")", kpi_v),
                ("Products", f"=SUMPRODUCT(1/COUNTIF({PRD},{PRD}))", kpi_v)]):
            ws.write(4, 1 + c, lab, kpi_l); ws.write_formula(5, 1 + c, f, fmt)
        ws.set_row(5, 30)
        ws.write("B8", "Month", head); ws.write("C8", "Sales (KRW)", headr); ws.write("D8", "Share", headr)
        r0 = 8
        for k, m in enumerate(months):
            r = r0 + k
            ws.write(r, 1, m, txt)
            ws.write_formula(r, 2, f"=SUMIFS({AMT},{MON},B{r+1})", num)
            ws.write_formula(r, 3, f"=IF($C${r0+len(months)+1}=0,0,C{r+1}/$C${r0+len(months)+1})", pct)
        rt = r0 + len(months)
        ws.write(rt, 1, "Total", tot); ws.write_formula(rt, 2, f"=SUM(C{r0+1}:C{rt})", totn); ws.write(rt, 3, "", tot)
        ws.write(rt + 2, 1, "Every figure on this page is a formula over the Clean data sheet, so it updates if a row is fixed.", note)
        ch = wb.add_chart({"type": "column"})
        ch.add_series({"categories": ["Summary", r0, 1, rt - 1, 1], "values": ["Summary", r0, 2, rt - 1, 2],
                       "fill": {"color": ACCENT}, "border": {"none": True}, "gap": 60,
                       "data_labels": {"value": True, "num_format": "#,##0.0,,\"M\"", "font": {"name": "Arial", "size": 9, "color": INK}}})
        biggest = df.groupby("month")["amount"].sum().idxmax()
        ch.set_title({"name": f"{biggest} was the strongest month", "name_font": {"name": "Arial", "size": 12, "bold": True, "color": INK}, "overlay": False})
        ch.set_legend({"none": True})
        ch.set_y_axis({"visible": False, "major_gridlines": {"visible": False}})
        ch.set_x_axis({"num_font": {"name": "Arial", "size": 9, "color": MUTED}, "line": {"color": LINE}})
        ch.set_chartarea({"border": {"none": True}}); ch.set_plotarea({"border": {"none": True}})
        ch.set_size({"width": 560, "height": 280})
        ws.insert_chart(rt + 4, 1, ch)

        # ---- By rep (rep x month grid of SUMIFS) ----
        br.set_landscape(); br.fit_to_pages(1, 0); br.hide_gridlines(2); br.freeze_panes(1, 1)
        br.write(0, 0, "Sales rep", head)
        for j, m in enumerate(months): br.write(0, 1 + j, m, headr)
        br.write(0, 1 + len(months), "Total", headr)
        for i, rp in enumerate(reps, start=1):
            br.write(i, 0, rp, txt)
            for j in range(len(months)):
                cl = chr(66 + j)
                br.write_formula(i, 1 + j, f"=SUMIFS({AMT},{REP},$A{i+1},{MON},{cl}$1)", num)
            br.write_formula(i, 1 + len(months), f"=SUM(B{i+1}:{chr(65+len(months))}{i+1})", num)
        last = len(reps) + 1
        br.write(last, 0, "Total", tot)
        for j in range(len(months) + 1):
            cl = chr(66 + j); br.write_formula(last, 1 + j, f"=SUM({cl}2:{cl}{last})", totn)
        br.set_column(0, 0, 16); br.set_column(1, len(months) + 1, 14)

        # ---- By product ----
        bp.set_landscape(); bp.fit_to_pages(1, 0); bp.hide_gridlines(2); bp.freeze_panes(1, 0)
        for c, h in enumerate(["Product", "Qty", "Sales (KRW)", "Share"]):
            bp.write(0, c, h, head if c == 0 else headr)
        for i, pr in enumerate(products, start=1):
            bp.write(i, 0, pr, txt)
            bp.write_formula(i, 1, f"=SUMIFS({QTY},{PRD},$A{i+1})", num)
            bp.write_formula(i, 2, f"=SUMIFS({AMT},{PRD},$A{i+1})", num)
            bp.write_formula(i, 3, f"=IF($C${len(products)+2}=0,0,C{i+1}/$C${len(products)+2})", pct)
        lp = len(products) + 1
        bp.write(lp, 0, "Total", tot); bp.write_formula(lp, 1, f"=SUM(B2:B{lp})", totn)
        bp.write_formula(lp, 2, f"=SUM(C2:C{lp})", totn); bp.write(lp, 3, "", tot)
        bp.set_column(0, 0, 18); bp.set_column(1, 3, 14)

        # ---- Issues: what was excluded and why ----
        iss.set_landscape(); iss.fit_to_pages(1, 0); iss.hide_gridlines(2); iss.freeze_panes(1, 0)
        for c, h in enumerate(["File", "Row", "Issue"]): iss.write(0, c, h, F(bold=True, font_color="#FFFFFF", bg_color=INK, align="center") if c == 1 else head)
        rows = log or [{"file": "-", "row": "-", "issue": "no issues"}]
        warn = F(bottom=1, bottom_color=LINE, font_color="#B45309")
        for i, e in enumerate(rows, start=1):
            iss.write(i, 0, e["file"], txt); iss.write(i, 1, e["row"], F(bottom=1, bottom_color=LINE, align="center")); iss.write(i, 2, e["issue"], warn)
        iss.set_column("A:A", 22); iss.set_column("B:B", 8); iss.set_column("C:C", 48)


if __name__ == "__main__":
    src, out = sys.argv[1], sys.argv[2]
    raw, log = load(src)
    df = clean(raw, log)
    write(df, log, out)
    print(f"rows in: {len(raw)}, clean rows: {len(df)}, issues logged: {len(log)}, total sales: {df['amount'].sum():,.0f}")
