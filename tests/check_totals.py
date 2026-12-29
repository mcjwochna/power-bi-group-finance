"""Add up the statement again from the source files, without Power BI. Writes EUR by month, company and line."""
import json
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
rates = pd.read_csv(DATA / "google-sheets" / "exchange_rates.csv").set_index(["month", "currency"])["eur_rate"]
parts = []

for path in sorted((DATA / "bigquery").glob("*.gz")):
    month = path.name[12:19]
    lines = pd.read_csv(path, usecols=["company_code", "currency_code", "gross_amount", "discount_amount", "return_amount", "product_cost"])
    total = lines.groupby(["company_code", "currency_code"]).sum()
    total = total.mul([rates[month, currency] for _, currency in total.index], axis=0).groupby(level=0).sum()
    for column, line, sign in [("gross_amount", "Gross sales", 1), ("discount_amount", "Discounts", -1),
                               ("return_amount", "Returns", -1), ("product_cost", "Product cost", -1)]:
        parts += [(month, company, line, sign * value) for company, value in total[column].items()]

seen = set()
lines = {f["Category"]: f["Statement Line"] for p in (DATA / "airtable" / "cost_categories").glob("*.json")
         for f in (r["fields"] for r in json.loads(p.read_text(encoding="utf-8"))["records"])}
for path in sorted((DATA / "airtable" / "supplier_invoices").glob("*.json")):
    for record in json.loads(path.read_text(encoding="utf-8"))["records"]:
        f = record["fields"]
        key = (f["Supplier"], f["Invoice No"])
        month = f["Invoice Date"][:7]
        if key in seen or (month, f["Currency"]) not in rates.index:
            continue
        seen.add(key)
        parts.append((month, f["Company"], lines.get(f.get("Category"), "Unassigned costs"), -f["Amount"] * rates[month, f["Currency"]]))

for path in (DATA / "sharepoint").glob("*.xlsx"):
    _, company, month = path.stem.split("_")
    for position, amount, currency in pd.read_excel(path, header=4).itertuples(index=False):
        parts.append((month, company, position, -amount * rates[month, currency]))

result = pd.DataFrame(parts, columns=["Month", "Company", "Line", "EUR"]).groupby(["Month", "Company", "Line"], as_index=False)["EUR"].sum()
result.to_csv(ROOT / "tests" / "expected_totals.csv", index=False, float_format="%.4f")
print(f"{len(result)} totals, net profit EUR {result['EUR'].sum():,.2f}")

model_file = ROOT / "tests" / "model_totals.csv"  # written by compare.ps1
if model_file.exists():
    model = pd.read_csv(model_file, names=["Month", "Company", "Line", "Model"])
    both = result.merge(model, how="outer", on=["Month", "Company", "Line"]).fillna(0)
    both["Difference"] = (both["EUR"] - both["Model"]).abs()
    print(f"{len(both)} totals compared with the model, {(both['Difference'] > 0.01).sum()} differences, largest {both['Difference'].max():.4f}")
