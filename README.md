# power-bi-group-finance

A Power BI report that replaces a crowded spreadsheet: four data sources, one semantic model, one income statement.

> Tested in Power BI Desktop on 28 December 2026. See [Test result](#test-result). The company (Tarnfell Group) is fictional and all data is synthetic, but the problems are real: I solve problems like these in my work.

**[Open the live report](https://app.powerbi.com/view?r=eyJrIjoiMzE5NzFkNTMtZTk5OC00ZGRjLWE2N2EtOTIwMjY4ODEwNDgxIiwidCI6ImZjMmExOTRlLTZlZGYtNDI3Ny04NzdmLTVkOGM4ZGZlZTJjMyIsImMiOjl9)** in the browser. You do not need an account. The live report is available until 25 February 2027, because it runs on a trial version of Microsoft Fabric. It has no mobile layout, so it may be harder to read on a phone.

![Overview page of the report](docs/report-after.png)

## The problem

A group of three companies sells outdoor equipment. Each month somebody copies numbers from four systems into one sheet. The sheet has 47 columns, two currencies and notes such as "ask accounting!".

![The spreadsheet that the report replaces](docs/report-before.png)

The sheet adds pounds to euros and counts two invoices twice. EBITDA for January to November 2026 is wrong by about 34,000 euros, and nothing in the sheet shows it. You can open it: [`before`](before).

## The solution

1. One model reads the four sources and converts each amount with the exchange rate of its month.
2. The layout of the income statement is a table. A new cost row needs a new line in that table, not a new measure.
3. A prepared table holds the totals. The model calculates it once, during the refresh, so the report is fast.
4. A separate page lists the records to correct, their source and the next step.
5. Incremental refresh loads again only the recent months of order lines.

![Income statement by month](docs/report-in-action.png)

The report follows the IBCS notation: AC = actual, PY = prior year, BU = budget, Δ = difference. Green and red appear only on differences: green is better, red is worse. Costs are negative.

## Try it in Power BI Desktop

1. Clone the repository to `C:\Group finance`:

   ```powershell
   git clone https://github.com/mcjwochna/power-bi-group-finance "C:\Group finance"
   ```

2. Open `model/Group finance.pbip`.
3. Select **Refresh**.

If you use another folder, change the parameter `DataFolder` first: **Transform data > Edit parameters**. Set it to the full path of your `data` folder.

In Power BI Desktop, hold Ctrl when you select a button in the report.

## Test result

### Speed

| Version | How it works | Time |
|---|---|---|
| First | One measure for each row. Each one looks up the exchange rate for every order line | 68.7 s |
| Current | One measure that reads the prepared totals | 0.08 s |

- This is one query with the layout of the page **Income statement**: 749,250 order lines, empty cache, median of three runs, Power BI Desktop on one laptop, 28 December 2026.
- I repeated the test on 29 December 2026: 62.9 s for the first version and 0.07 to 0.14 s for the current one.
- It is not the loading time of a page in the Power BI service. The full query of that page also has colors and the comparison with the prior year. It takes about 0.7 s.

The first version stays in the hidden measure folder `9 Performance test`, so you can repeat the test.

### Correct numbers

| Check | Compared | Differences |
|---|---|---|
| First version against the current version, in EUR, GBP and USD | 7,584 values | 0 |
| Model against the source files, added up in Python without Power BI | 2,003 totals | 0 |
| Mistakes that I put in the sample data on purpose | 31 mistakes | All 31 found |

The page **Data checks** shows these 31 records. It is hidden from the menu and opens with the amber button.

![Data checks page with 31 records to correct](docs/report-checks.png)

### Incremental refresh

The table `Sales` has a refresh policy. It keeps three full years and the current one, and loads again only the latest months. I simulated the arrival of November 2026:

| Refresh of the order lines | Files | Rows | Time |
|---|---|---|---|
| Full load | 35 | 749,250 | 8.2 s |
| Incremental | 4 | 92,084 | 1.7 s |

- The totals by month and company are the same after both: 105 rows, 0 differences.
- Median of five runs, Power BI Desktop on one laptop, 29 December 2026. The script `incremental.ps1` creates the partitions in the local model.
- I repeated the test on the same day: 9.2 s for the full load and 1.8 s for the incremental one.
- It also works in the Power BI service. On 29 December 2026, the second refresh loaded again only the 3 latest of 9 partitions. There the model reads the same files from this repository.

### Repeat the tests

Open the report in Power BI Desktop and find the port of the model. DAX Studio shows it in the status bar. The two PowerShell scripts also need DAX Studio, because they use its library.

```powershell
pip install -r requirements.txt
tests\compare.ps1 -Port <port> -Currency EUR
python tests\check_totals.py
tests\measure_time.ps1 -Port <port>
```

Test the incremental refresh on a separate copy of the project. Set `DataFolder`, open the copy, do not select **Refresh**, run the script and close Power BI Desktop without saving:

```powershell
tests\incremental.ps1 -Port <port> -Runs 5
```

`compare.ps1` with `EUR` also saves the totals of the model, and `check_totals.py` compares them with the source files. The time test takes a few minutes, because the first version is slow.

## How the model is organised

![Query folders: sources, fact tables and dimension tables](docs/report-queries.jpeg)

- **16 tables, 83 measures, 18 relationships.** Shared dimensions filter the facts in one direction.
- **`Income Statement`** holds the layout: sections, rows, their order and how to calculate each one.
- **`Statement Totals`** holds the prepared totals by month, company, row and currency.
- **`Reporting Currency`** holds the currencies that the reader can pick: EUR, GBP and USD.
- **`RangeStart` and `RangeEnd`** choose the months of order lines. The query checks the month in the file name, so it does not open the other files.
- **Query folders** follow the way of the data: sources, fact tables, dimension tables. Each source has its own subfolder.
- **Measure folders** have numbers, and subfolders split actual, prior year and budget.
- **Every table and measure has a description.**

## Sources

The project does not connect to real systems. It reads local files with the same shape. With real systems, only the queries in the folder `3 Sources` and the function `AirtableTable` change:

| Source | Sample files | First step with the real system |
|---|---|---|
| BigQuery | One gzip CSV for each month | `GoogleBigQuery.Database`, with a filter on `order_date` between `RangeStart` and `RangeEnd` |
| Airtable | JSON pages with 100 records, empty fields missing | `Web.Contents` with the `offset` of the next page |
| SharePoint | One Excel workbook for each company and month | `SharePoint.Files` |
| Google Sheets | CSV, months in columns | `GoogleSheets.Contents` |

## What is inside

| Folder | Content |
|---|---|
| `model` | Power BI project: semantic model (TMDL) and report (PBIR) |
| `data` | Sample files of the four sources |
| `before` | The spreadsheet that the report replaces |
| `scripts` | Create the data, the spreadsheet, the model and the report |
| `tests` | Compare the numbers and measure the time |
| `docs` | Pictures for this page |

To build everything again, close Power BI Desktop and run:

```powershell
python scripts\generate_data.py
python scripts\build_before.py
python scripts\build_model.py
python scripts\build_report.py
```

`build_model.py` sets `DataFolder` to the folder of your copy.

## When to use this approach

- A report repeats the same slow totals in many cells.
- Readers filter by a few known fields, such as month, company and currency.

## Limits

- The prepared totals work only with date, company and currency. Sales by product read the order lines, but look up the rate once for each month and currency.
- Incremental refresh covers only the order lines. The other tables are small and load in full, and the prepared totals are calculated again at each refresh.
- A correction of an older month needs a full load. The incremental refresh sees only the latest months.
- There are no access rules (row-level security).
- The budget covers only 2026.

## License

[MIT](LICENSE)
