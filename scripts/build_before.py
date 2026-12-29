"""Write the "before" workbook: the same year as in the report, kept by hand in one crowded sheet.

It holds two typical mistakes: UK amounts stay in GBP, and invoices that somebody typed in twice count twice.
"""
import json
from pathlib import Path

import pandas as pd
import xlsxwriter

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
MONTHS = [f"2026-{m:02d}" for m in range(1, 12)]
totals = pd.read_csv(ROOT / "tests" / "expected_totals.csv")
rates = pd.read_csv(DATA / "google-sheets" / "exchange_rates.csv").set_index(["month", "currency"])["eur_rate"]
value = {(r.Month, r.Company, r.Line): r.EUR for r in totals.itertuples()}

# The second copy of an invoice is a cost here; the report leaves it out.
seen = set()
category_line = {"Shipping": "Shipping and packaging"}
for path in sorted((DATA / "airtable" / "supplier_invoices").glob("*.json")):
    for record in json.loads(path.read_text(encoding="utf-8"))["records"]:
        f = record["fields"]
        key, month = (f["Supplier"], f["Invoice No"]), f["Invoice Date"][:7]
        if key in seen and month in MONTHS:
            line = category_line.get(f["Category"], f["Category"])
            value[month, f["Company"], line] = value.get((month, f["Company"], line), 0) - f["Amount"] * rates[month, f["Currency"]]
        seen.add(key)

ROWS = [  # code, label in the sheet, statement line, colour, number format
    ("4010", "GRS SLS (all chan.)", "Gross sales", "#FFFF00", "#,##0.00"),
    ("4015", "disc. / promo", "Discounts", "#FFFF00", "#,##0.0"),
    ("4090", "RTN + refunds", "Returns", "#FFCC99", "#,##0"),
    ("", "NET ???", ["Gross sales", "Discounts", "Returns"], "#00FF00", "#,##0.00"),
    ("5001", "COGS prod", "Product cost", "#FF99CC", "#,##0.00"),
    ("5007", "freight+pack", "Shipping and packaging", "#FF99CC", "0.00"),
    ("5011", "PSP fees", "Payment fees", "#FFFFFF", "#,##0"),
    ("6100", "Salaries (gross) k", "Salaries", "#CCFFFF", "0.0"),
    ("6110", "soc. charges k", "Social charges", "#CCFFFF", "0.0"),
    ("6200", "rent", "Rent", "#FFFFFF", "#,##0.00"),
    ("6210", "util. (el, water)", "Utilities", "#FFFFFF", "#,##0"),
    ("6305", "Adv. online", "Online ads", "#FFCC00", "#,##0.00"),
    ("6306", "Adv. events/other", "Events", "#FFCC00", "#,##0"),
    ("6400", "SW licences", "Software", "#FFFFFF", "0.00"),
    ("6410", "audit+legal", "Professional services", "#E6B8B7", "#,##0"),
    ("6420", "insur.", "Insurance", "#FFFFFF", "0.00"),
    ("6430", "travel", "Travel", "#FFFFFF", "#,##0"),
    ("6999", "??? check", "Unassigned costs", "#FF0000", "#,##0"),
    ("", "EBITDA v2", "EBITDA", "#00FF00", "#,##0.00"),
    ("7100", "depr.", "Depreciation", "#D9D9D9", "#,##0"),
    ("7200", "interest", "Interest", "#D9D9D9", "0.00"),
    ("7900", "CIT", "Income tax", "#D9D9D9", "#,##0"),
    ("", "RESULT", "Net profit", "#FF6600", "#,##0"),
]
ABOVE_EBITDA = [r[2] for r in ROWS[:18] if isinstance(r[2], str)]
ALL = ABOVE_EBITDA + ["Depreciation", "Interest", "Income tax"]
HEAD = ["Jan", "FEB 26", "03.2026", "Apr-26", "May", "6", "July", "AUG", "09/26", "Oct.", "Nov (prelim)"]
HEAD_COLORS = ["#92D050", "#FFC000", "#00B0F0", "#FF99FF"]


def amount(month, company, line):
    if isinstance(line, str):
        line = {"EBITDA": ABOVE_EBITDA, "Net profit": ALL}.get(line, [line])
    total = sum(value.get((month, company, name), 0) for name in line)
    return total / rates[month, "GBP"] if company == "UKI" else total


book = xlsxwriter.Workbook(ROOT / "before" / "PnL_2026_FINAL_v7 (2).xlsx")
book.set_properties({"author": "", "title": ""})
sheet = book.add_worksheet("PnL FINAL v7")
for name in ("PnL FINAL v6 OLD", "budget copy", "fx", "inv export 11", "Sheet3"):
    book.add_worksheet(name)
sheet.set_column(0, 0, 5)
sheet.set_column(1, 1, 15)
sheet.set_column(2, 2, 1.5)
sheet.set_column(3, 60, 8.6)
sheet.set_column(5, 5, 4.5)   # too narrow: Excel shows ####
sheet.set_column(17, 17, 4.5)
cell = {"font_name": "Calibri", "font_size": 9, "border": 1, "border_color": "#808080"}
sheet.merge_range(0, 0, 0, 9, "P&L 2026 all comp. - UPDATED 04.12 - DO NOT CHANGE COLUMNS!!", book.add_format(
    {"bold": True, "font_size": 14, "font_color": "#FF0000", "bg_color": "#FFFF00", "font_name": "Arial"}))
sheet.merge_range(0, 10, 0, 18, "UK = GBP, rest EUR (fx see tab fx, not updated since Sept)", book.add_format(
    {"italic": True, "font_size": 9, "font_color": "#7030A0"}))
for m, head in enumerate(HEAD):
    sheet.merge_range(2, 3 + 4 * m, 2, 6 + 4 * m, head, book.add_format(
        {"bold": True, "align": ["center", "left", "right"][m % 3], "bg_color": HEAD_COLORS[m % 4], "border": 2, "font_name": "Arial", "font_size": 10}))
    for i, company in enumerate(["RTL", "ONL", "UKI", "TOT"]):
        sheet.write(3, 3 + 4 * m + i, company + ("*" if company == "UKI" else ""), book.add_format(
            {**cell, "bold": i == 3, "bg_color": ["#DDEBF7", "#FCE4D6", "#E2EFDA", "#BFBFBF"][i], "rotation": 45 if m % 2 else 0}))
sheet.write(3, 0, "acc", book.add_format(cell))
sheet.write(3, 1, "ITEM", book.add_format({**cell, "bold": True}))
row = 4
for n, (code, label, line, color, fmt) in enumerate(ROWS):
    total_row = code == ""
    sheet.write(row, 0, code, book.add_format({**cell, "font_color": "#808080"}))
    sheet.write(row, 1, label, book.add_format({**cell, "bg_color": color, "bold": total_row, "font_name": "Times New Roman" if n % 5 == 1 else "Calibri"}))
    scale = 1000 if label.endswith(" k") else 1
    for m, month in enumerate(MONTHS):
        for i, company in enumerate(["RTL", "ONL", "UKI"]):
            shade = "#FFFF99" if (n * 7 + m * 3 + i) % 23 == 0 else color if total_row or i == 1 and n % 4 == 0 else "#FFFFFF"
            style = {**cell, "num_format": fmt, "bg_color": shade, "bold": total_row}
            if (n * 5 + m + i) % 31 == 0:
                style["font_color"] = "#FF0000"
            sheet.write_number(row, 3 + 4 * m + i, amount(month, company, line) / scale, book.add_format(style))
        first = xlsxwriter.utility.xl_rowcol_to_cell(row, 3 + 4 * m)
        last = xlsxwriter.utility.xl_rowcol_to_cell(row, 5 + 4 * m)
        formula = "=#REF!+J12" if (n, m) in ((5, 1), (14, 3)) else f"=SUM({first}:{last})"
        sheet.write_formula(row, 6 + 4 * m, formula, book.add_format({**cell, "num_format": fmt, "bold": True, "bg_color": "#D9D9D9" if not total_row else color}))
    row += 2 if n in (3, 6, 17) else 1
notes = [(10, 8, "why different than v6?"), (14, 12, "ask accounting!"), (21, 4, "from the invoice list, maybe twice"), (24, 14, "k or full??")]
for r, c, text in notes:
    sheet.write_comment(r, c, text, {"visible": True, "x_scale": 1.0, "y_scale": 0.45, "color": "#FFFFCC", "font_size": 9, "author": ""})
sheet.merge_range(row + 1, 1, row + 1, 9, "Nov = without 2 suppliers, marketing says other number (see mail)", book.add_format(
    {"bg_color": "#FF99CC", "bold": True, "font_size": 10}))
sheet.write(row + 2, 1, "check sum", book.add_format({**cell, "font_color": "#FF0000"}))
sheet.write_formula(row + 2, 3, "=D8-D5-D6-D7+1", book.add_format({**cell, "num_format": "0.00"}))
book.close()

wrong = sum(amount(m, c, "EBITDA") for m in MONTHS for c in ("RTL", "ONL", "UKI"))
right = totals[totals["Month"].isin(MONTHS) & totals["Line"].isin(ABOVE_EBITDA)]["EUR"].sum()
in_eur = sum(value.get((m, c, l), 0) for m in MONTHS for c in ("RTL", "ONL", "UKI") for l in ABOVE_EBITDA)
print(f"EBITDA Jan-Nov 2026: report {right:,.0f} EUR | sheet adds EUR and GBP {wrong:,.0f} | twice-typed invoices {in_eur - right:,.0f} | mixed currency {wrong - in_eur:,.0f}")
