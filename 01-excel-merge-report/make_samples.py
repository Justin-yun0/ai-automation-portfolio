"""Create messy sample sales files (fictional data) for the demo."""
import random, sys
from pathlib import Path
import pandas as pd

out = Path(sys.argv[1] if len(sys.argv) > 1 else "sample_input")
out.mkdir(parents=True, exist_ok=True)
random.seed(7)
reps = ["Kim", "Lee", "Park", "Choi"]
products = ["Filter A", "Filter B", "Pump S", "Sensor X"]

def rows(month, n):
    for _ in range(n):
        d = f"2026-{month:02d}-{random.randint(1,28):02d}"
        q = random.randint(1, 20)
        p = random.choice([12000, 35000, 180000, 54000])
        yield d, random.choice(reps), random.choice(products), q, p

# File 1: clean-ish English headers
df1 = pd.DataFrame(rows(9, 25), columns=["Date", "Sales Rep", "Product", "Qty", "Unit Price"])
df1.to_excel(out / "sales_2026_09.xlsx", index=False)

# File 2: Korean headers, amounts as text with commas, dates in another format
r2 = list(rows(10, 25))
df2 = pd.DataFrame({
    "일자": [d.replace("-", ".") for d, *_ in r2],
    "담당자": [r for _, r, *_ in r2],
    "품목": [x[2].lower() for x in r2],
    "수량": [q for *_, q, _ in r2],
    "단가": [f"{p:,}원" for *_, p in r2],
})
df2 = pd.concat([df2, df2.iloc[:3]])  # duplicates
df2.to_excel(out / "매출_10월.xlsx", index=False)

# File 3: CSV, different names, blank rows, a bad value
r3 = list(rows(11, 25))
df3 = pd.DataFrame(r3, columns=["order_date", "rep", "item", "quantity", "price"])
df3["quantity"] = df3["quantity"].astype(object)
df3.loc[5, "quantity"] = "n/a"
df3 = pd.concat([df3.iloc[:10], pd.DataFrame([[None]*5], columns=df3.columns), df3.iloc[10:]])
df3.to_csv(out / "nov_export.csv", index=False)
print("samples written to", out)
