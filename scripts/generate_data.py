"""Create the sample data of the fictional Tarnfell Group (outdoor equipment, three companies).

Every file has the shape of the system it stands for:
  bigquery/       order lines, one gzip CSV per month, as a BigQuery export writes them
  airtable/       JSON pages of 100 records, as the Airtable REST API returns them (empty fields are missing)
  sharepoint/     one month-end Excel workbook per company and month
  google-sheets/  budget (months in columns) and exchange rates as CSV

The seed is fixed, so every run gives the same data. Some records are wrong on purpose: see MISTAKES.
"""
import json
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook

DATA = Path(__file__).resolve().parent.parent / "data"
SALES_LINES = 750_000
MONTHS = pd.period_range("2024-01", "2026-11", freq="M")
BUDGET_YEAR = 2026
rng = np.random.default_rng(20261228)

COMPANIES = {  # code: (home currency, share of order lines, yearly growth)
    "RTL": ("EUR", 0.42, 0.05),
    "ONL": ("EUR", 0.37, 0.13),
    "UKI": ("GBP", 0.21, -0.03),
}
MARKETS = {  # company: [(channel, country, currency, share)]
    "RTL": [("STORE", "NL", "EUR", 0.45), ("STORE", "DE", "EUR", 0.35), ("STORE", "BE", "EUR", 0.20)],
    "ONL": [("WEB", "DE", "EUR", 0.34), ("WEB", "FR", "EUR", 0.20), ("WEB", "SE", "SEK", 0.14),
            ("WEB", "CH", "CHF", 0.10), ("MARKET", "DE", "EUR", 0.14), ("MARKET", "FR", "EUR", 0.08)],
    "UKI": [("STORE", "GB", "GBP", 0.55), ("WEB", "GB", "GBP", 0.30), ("WEB", "IE", "EUR", 0.15)],
}
SEASON = np.array([0.78, 0.76, 0.90, 1.00, 1.12, 1.20, 1.14, 0.98, 0.92, 0.94, 1.14, 1.32])
RATE_START = {"EUR": 1.0, "GBP": 1.165, "USD": 0.925, "SEK": 0.0885, "CHF": 1.045}  # EUR for one unit
CATEGORIES = {  # product category: (share of lines, lowest price, highest price, cost share, products)
    "Jackets": (0.17, 69, 260, 0.49, 14), "Footwear": (0.19, 59, 190, 0.52, 14),
    "Backpacks": (0.13, 39, 170, 0.48, 10), "Tents and sleeping": (0.08, 49, 390, 0.55, 10),
    "Climbing": (0.11, 15, 140, 0.51, 10), "Accessories": (0.32, 6, 45, 0.40, 18),
}
INVOICE_COSTS = {  # cost category: (share of net sales, invoices a month, suppliers)
    "Shipping": (0.041, 6, ["Parcelo", "Northway Freight", "BoxLane"]),
    "Payment fees": (0.013, 3, ["Paylane Services", "Cardwell Pay"]),
    "Utilities": (0.011, 4, ["Voltara Energy", "Clearbrook Water"]),
    "Online ads": (0.047, 5, ["Adloom", "Searchlight Media"]),
    "Events": (0.012, 2, ["Summit Days", "Trailfest"]),
    "Software": (0.010, 4, ["Stackwell", "Ledgerly", "Shopframe"]),
    "Professional services": (0.009, 2, ["Marlowe Audit", "Finch Legal"]),
    "Insurance": (0.004, 1, ["Harbourline Cover"]),
    "Travel": (0.005, 3, ["Railhop", "Staywell Rooms"]),
}
CLOSING_COSTS = {  # position in the month-end workbook: share of the net sales of an average month
    "Rent": 0.062, "Salaries": 0.128, "Social charges": 0.029,
    "Depreciation": 0.021, "Interest": 0.006,
}
TAX_RATE = 0.22
MISTAKES = {"no category": 14, "duplicate": 9, "unknown currency": 4, "wrong year": 3}


def exchange_rates():
    rows = []
    for currency, start in RATE_START.items():
        steps = np.zeros(len(MONTHS)) if currency == "EUR" else rng.normal(0, 0.008, len(MONTHS))
        for month, rate in zip(MONTHS, start * np.exp(np.cumsum(steps))):
            rows.append((month, currency, round(float(rate), 6)))
    return pd.DataFrame(rows, columns=["month", "currency", "eur_rate"])


def product_list():
    rows = []
    for category, (share, low, high, cost, count) in CATEGORIES.items():
        for n in range(1, count + 1):
            rows.append((f"{category[:3].upper()}-{n:02d}", f"{category} {n:02d}", category,
                         round(float(rng.uniform(low, high)), 2), cost * float(rng.uniform(0.93, 1.07)), share / count))
    return pd.DataFrame(rows, columns=["code", "name", "category", "price", "cost", "weight"])


def order_lines(products, rates):
    """One frame per month with the columns of the BigQuery table."""
    weight = {(m, c): SEASON[m.month - 1] * share * (1 + growth) ** ((m.year - 2024) + (m.month - 1) / 12)
              for m in MONTHS for c, (_, share, growth) in COMPANIES.items()}
    scale = SALES_LINES / sum(weight.values())
    price, cost = products["price"].to_numpy(), products["cost"].to_numpy()
    p = products["weight"].to_numpy() / products["weight"].sum()
    for month in MONTHS:
        parts = []
        eur_rate = rates[rates["month"] == month].set_index("currency")["eur_rate"]
        for company in COMPANIES:
            n = int(weight[month, company] * scale * rng.uniform(0.96, 1.04))
            item = rng.choice(len(products), n, p=p)
            market = rng.choice(len(MARKETS[company]), n, p=[m[3] for m in MARKETS[company]])
            channel, country, currency = (np.array([m[i] for m in MARKETS[company]])[market] for i in range(3))
            quantity = rng.choice([1, 2, 3], n, p=[0.83, 0.13, 0.04])
            local = price[item] / eur_rate.loc[currency].to_numpy() * 1.02 ** (month.year - 2024)
            gross = quantity * local
            sale = rng.random(n) < (0.34 if month.month in (1, 7, 11) else 0.16)
            discount = np.where(sale, gross * rng.choice([0.1, 0.2, 0.3], n), 0)
            returned = np.where(rng.random(n) < np.where(channel == "STORE", 0.03, 0.09), gross - discount, 0)
            product_cost = np.where(returned > 0, 0, gross * cost[item])
            parts.append(pd.DataFrame({
                "order_date": month.start_time + pd.to_timedelta(rng.integers(0, month.days_in_month, n), unit="D"),
                "company_code": company, "channel_code": channel, "country_code": country,
                "product_code": products["code"].to_numpy()[item], "currency_code": currency, "quantity": quantity,
                "gross_amount": gross.round(2), "discount_amount": discount.round(2),
                "return_amount": returned.round(2), "product_cost": product_cost.round(2)}))
        yield month, pd.concat(parts).sort_values("order_date", kind="stable")


def airtable_pages(table, records):
    """The API returns 100 records a page and leaves out empty fields."""
    folder = DATA / "airtable" / table
    folder.mkdir(parents=True, exist_ok=True)
    pages = [records[i:i + 100] for i in range(0, len(records), 100)]
    for n, page in enumerate(pages, 1):
        body = {"records": [{"id": f"rec{table[:3]}{(n - 1) * 100 + i:06d}",
                             "fields": {k: v for k, v in fields.items() if v is not None}}
                            for i, fields in enumerate(page, 1)]}
        if n < len(pages):
            body["offset"] = f"page{n + 1}"
        (folder / f"page_{n:03d}.json").write_text(json.dumps(body, indent=1), encoding="utf-8")


def supplier_invoices(net_sales):
    """net_sales: EUR by (month, company)."""
    invoices, number = [], 1000
    for (month, company), net in net_sales.items():
        home = COMPANIES[company][0]
        for category, (share, count, suppliers) in INVOICE_COSTS.items():
            if company == "ONL" and category == "Utilities":
                share, count = share / 5, 1
            if company == "ONL" and category in ("Shipping", "Online ads"):
                share *= 1.5
            if category == "Online ads" and month.year == 2026 and month.month >= 7:
                share *= 1.25
            parts = rng.dirichlet(np.full(count, 6.0)) * net * share * rng.uniform(0.92, 1.08)
            for part in parts:
                number += 1
                invoices.append({
                    "Invoice No": f"INV-{number}", "Supplier": str(rng.choice(suppliers)), "Company": company,
                    "Category": category,
                    "Invoice Date": f"{month}-{rng.integers(1, month.days_in_month + 1):02d}",
                    "Amount": round(float(part) / (HOME_RATE[month] if home == "GBP" else 1), 2), "Currency": home})
    picks = rng.choice(len(invoices), sum(MISTAKES.values()), replace=False)
    groups = np.split(picks, np.cumsum(list(MISTAKES.values()))[:-1])
    for i in groups[0]:
        invoices[i]["Category"] = None
    for i in groups[2]:
        invoices[i]["Currency"] = "NOK"
    for i in groups[3]:
        invoices[i]["Invoice Date"] = "2062" + invoices[i]["Invoice Date"][4:]
    for i in sorted(groups[1], reverse=True):  # the same invoice typed in twice
        invoices.insert(i + int(rng.integers(1, 40)), dict(invoices[i]))
    return invoices


def closing_workbooks(net_sales, profit_before_tax):
    folder = DATA / "sharepoint"
    folder.mkdir(parents=True, exist_ok=True)
    average = {c: np.mean([v for (_, company), v in net_sales.items() if company == c]) for c in COMPANIES}
    closing = {}
    for (month, company), _ in net_sales.items():
        home = COMPANIES[company][0]
        amounts = {}
        for position, share in CLOSING_COSTS.items():
            if company == "ONL":
                share *= {"Rent": 0.35, "Salaries": 0.8, "Social charges": 0.8}.get(position, 1)
            raise_ = 1.035 ** (month.year - 2024)
            amounts[position] = average[company] * share * raise_ * rng.uniform(0.985, 1.015)
        result = profit_before_tax[month, company] - sum(amounts.values())
        amounts["Income tax"] = max(0.0, result * TAX_RATE)
        if (str(month), company) == ("2026-10", "RTL"):  # a line that is missing on purpose
            del amounts["Depreciation"]
        rate = HOME_RATE[month] if home == "GBP" else 1
        closing[month, company] = {k: round(float(v) / rate, 2) for k, v in amounts.items()}
        book = Workbook()
        sheet = book.active
        sheet.title = "Close"
        sheet.append(["Month-end close", None, None])
        sheet.append(["Company", company, None])
        sheet.append(["Prepared in", home, None])
        sheet.append([])
        sheet.append(["Position", "Amount", "Currency"])
        for position, amount in closing[month, company].items():
            sheet.append([position, amount, home])
        book.save(folder / f"Close_{company}_{month}.xlsx")


def budget_sheet(actual):
    """Budget in EUR by company and statement line, months in columns; made from the prior year."""
    plan_change = {"RTL": 1.07, "ONL": 1.12, "UKI": 1.02}
    rows = []
    for (company, line), values in actual.items():
        rows.append([company, line] + [int(round(v * plan_change[company], -2)) for v in values])
    names = [pd.Period(f"{BUDGET_YEAR}-{m:02d}").strftime("%b") for m in range(1, 13)]
    return pd.DataFrame(rows, columns=["Company", "Line"] + names)


def write_month(month, frame):
    frame.to_csv(DATA / "bigquery" / f"order_lines_{month}.csv.gz", index=False, date_format="%Y-%m-%d",
                 compression={"method": "gzip", "compresslevel": 5, "mtime": 0})


if __name__ == "__main__":
    for old in DATA.rglob("*.*"):  # files only: OneDrive can lock a folder that is being deleted
        if old.is_file():
            old.unlink()
    for name in ("bigquery", "google-sheets"):
        (DATA / name).mkdir(parents=True, exist_ok=True)

    rates = exchange_rates()
    HOME_RATE = rates[rates["currency"] == "GBP"].set_index("month")["eur_rate"]
    products = product_list()

    net_sales, margin, sales_eur, lines = {}, {}, {}, 0
    writers = ProcessPoolExecutor(max_workers=4)
    writes = []
    for month, frame in order_lines(products, rates):
        writes.append(writers.submit(write_month, month, frame))
        lines += len(frame)
        rate = frame["currency_code"].map(rates[rates["month"] == month].set_index("currency")["eur_rate"])
        money = frame[["gross_amount", "discount_amount", "return_amount", "product_cost"]].mul(rate, axis=0)
        for company, row in money.groupby(frame["company_code"]).sum().iterrows():
            sales_eur[month, company] = row
            net_sales[month, company] = row["gross_amount"] - row["discount_amount"] - row["return_amount"]
            margin[month, company] = net_sales[month, company] - row["product_cost"]

    for write in writes:
        write.result()  # stops the script when a file was not written
    writers.shutdown()

    invoices = supplier_invoices(net_sales)
    invoiced = {}
    for i in invoices:
        if i["Invoice Date"] < "2030" and i["Currency"] != "NOK":
            month = pd.Period(i["Invoice Date"][:7])
            rate = HOME_RATE[month] if i["Currency"] == "GBP" else 1
            key = (month, i["Company"], i["Category"])
            invoiced[key] = invoiced.get(key, 0) + i["Amount"] * rate
    before_closing = {k: margin[k] - sum(invoiced.get((*k, c), 0) for c in INVOICE_COSTS) for k in margin}
    closing_workbooks(net_sales, before_closing)

    airtable_pages("supplier_invoices", invoices)
    airtable_pages("products", [{"Product Code": r.code, "Product": r.name_, "Category": r.category}
                                for r in products.rename(columns={"name": "name_"}).itertuples()])
    airtable_pages("cost_categories", [{"Category": c, "Statement Line": line} for c, line in {
        "Shipping": "Shipping and packaging", "Payment fees": "Payment fees", "Utilities": "Utilities",
        "Online ads": "Online ads", "Events": "Events", "Software": "Software",
        "Professional services": "Professional services", "Insurance": "Insurance", "Travel": "Travel"}.items()])

    # Budget 2026: the year 2025 by line, plus the planned growth.
    lines_2025 = {}
    for m in range(1, 13):
        month = pd.Period(f"{BUDGET_YEAR - 1}-{m:02d}")
        for company in COMPANIES:
            def add(line, value):
                lines_2025.setdefault((company, line), [0.0] * 12)[m - 1] += value
            row = sales_eur[month, company]
            add("Gross sales", row["gross_amount"])
            add("Discounts", -row["discount_amount"])
            add("Returns", -row["return_amount"])
            add("Product cost", -row["product_cost"])
            for category in INVOICE_COSTS:
                name = "Shipping and packaging" if category == "Shipping" else category
                add(name, -invoiced.get((month, company, category), 0))
            book = pd.read_excel(DATA / "sharepoint" / f"Close_{company}_{month}.xlsx", header=4)
            rate = HOME_RATE[month] if COMPANIES[company][0] == "GBP" else 1
            for position, amount in zip(book["Position"], book["Amount"]):
                add(position, -amount * rate)
    budget_sheet(lines_2025).to_csv(DATA / "google-sheets" / "budget_2026.csv", index=False)
    rates.assign(month=rates["month"].astype(str)).to_csv(DATA / "google-sheets" / "exchange_rates.csv", index=False)

    years = pd.Series(net_sales).groupby(lambda k: k[0].year).sum()
    print(f"order lines {lines:,}, invoices {len(invoices):,}, workbooks {len(net_sales)}")
    print("net sales EUR", years.round(0).to_dict())
