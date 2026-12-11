# P1 — Excel Sales Dashboard for a Retail Shop: Full Documentation

I am Muhammad Hashir. I built this project as a sample Excel dashboard delivery for a small retail shop.
This document explains the whole project in detail: the problem, the data, how the workbook is built, the
formulas behind every number, how I checked the results, and the honest limits.

One point first, because it matters. The shop in this project, BrightMart Retail, is fictional. All 720
transactions are SAMPLE / demo data that I generated for this project. No real client data is in this repo,
and I do not claim any real client history. The skill, the workbook design, and the formulas are real. The
numbers below describe the sample data only.

## 1. Overview

This project is a one-page sales dashboard in Microsoft Excel.

The deliverable is one workbook: `BrightMart_Sales_Dashboard.xlsx`. It has three sheets:

- **Dashboard** — the page the shop owner opens. It shows six KPIs, a monthly summary table, a category
  summary table, a ranked list of all 20 products, and two charts.
- **Data** — the 720 sample transactions, held in an Excel Table named `SalesData`, with filters and frozen
  panes.
- **README** — a short guide inside the workbook itself.

Every total on the Dashboard is a live Excel formula. Nothing is typed in by hand. If a row on the Data
sheet changes, the KPIs, the three tables, and both charts update from the same formulas.

The sample period is January to June 2026. The first transaction is dated 2026-01-03 and the last is dated
2026-06-30. All money is in Pakistani rupees (PKR).

I also wrote a Python build script, `build_dashboard.py`, that regenerates the whole workbook from scratch.
It uses a fixed random seed (42), so anyone who runs it gets the same 720 rows and the same totals I quote
here. The workbook itself needs no code to run. It uses standard Excel formulas only: no macros and no
add-ins.

The repo also contains `PACKAGE-NOTE.md`, which describes how I sell this same build as a freelance package
(Basic, Standard, and Premium tiers), and two screenshots of the live workbook in `screenshots/`.

## 2. Business problem

A small retail owner usually has sales records in a notebook or a plain spreadsheet. The records exist, but
they do not answer simple questions quickly:

- How much did we sell this month?
- Which category and which product bring in the most money?
- Which months are strong and which are weak?
- What is our average order value?

The business question behind this dashboard is:

> "Show me my whole business on one page: how much did we sell, what
> is selling best, and which months are strong or weak?"

The owner does not need a 40-page report. They need one page they can open every morning. They also need the
numbers to be right without re-typing totals by hand, because hand-typed totals go wrong and nobody can tell
where the error came from.

So the design rules I set for myself were:

1. One Dashboard sheet holds everything important.
2. Every total is a formula that points at the Data sheet.
3. The Data sheet stays simple: one row per order, plain columns.
4. The Dashboard is print-ready, so it can go on a wall or into a meeting.
5. A real shop can reuse the file by replacing the sample rows with their own transactions, keeping the same
   columns.

## 3. What it delivers

The Dashboard sheet delivers six KPIs at the top:

| KPI | Sample value |
|---|---:|
| Total Sales | PKR 3,469,346 |
| Total Orders | 720 |
| Average Order Value | PKR 4,819 |
| Total Units Sold | 1,262 |
| Best Category | Home & Kitchen |
| Best Product | Dinner Set 24pc |

Below the KPIs there are three tables:

- **Monthly summary** — for each month from January to June 2026: orders, units, sales, and share of total
  sales.
- **Sales by category** — the same four measures for each of the five categories, with a data bar on the
  sales column so the biggest category is visible at a glance.
- **Products ranked by sales** — all 20 products, ranked from highest sales to lowest, each with orders,
  units, sales, share of total sales, and its category.

Then there are two charts:

- A column chart of monthly sales (January to June).
- A bar chart of sales by category.

Both charts read from the tables above them, so they move when the data moves.

The Data sheet delivers the transaction list itself: 720 rows in an Excel Table (`SalesData`) with
AutoFilter on, the header row frozen, alternating row shading, and a formula in every Sales cell. In Excel,
the owner can click inside the table and use Insert → Slicer to add one-click filters for Category, Region,
or Channel. I did not pre-build the slicers; the README sheet explains how to add them.

Print setup is part of the delivery. The Dashboard is set to A3, landscape, fit to one page, with a print
area that covers the KPIs, tables, and both charts. The Data sheet prints landscape, fitted to the page
width, with the header row repeating on every page.

## 4. Data

All data in this project is SAMPLE data. I generated it in `build_dashboard.py` with a fixed seed (42), so
it is fully reproducible. There are no customer names, phone numbers, or payment details in the data, by
design.

The Data sheet has 720 rows and 9 columns:

| Column | Type | Meaning |
|---|---|---|
| Order ID | Text | `ORD-0001` to `ORD-0720`, in date order |
| Order Date | Date | Transaction date, `yyyy-mm-dd` format |
| Product | Text | One of 20 products |
| Category | Text | One of 5 categories |
| Region | Text | One of 5 regions |
| Channel | Text | In-Store, Online, or WhatsApp Order |
| Quantity | Whole number | Units on this line, 1 to 5 |
| Unit Price (PKR) | Whole number | Price per unit for this sale |
| Sales (PKR) | Formula | `= Quantity × Unit Price`, never typed |

In this sample, each Order ID appears exactly once. One row is one order. That is a simplification I made on
purpose, and section 12 explains what changes with multi-line orders.

The 20 products sit in 5 categories, 4 products per category:

- **Groceries:** Basmati Rice 5kg, Cooking Oil 5L, Wheat Flour 10kg, Tea Leaves 1kg.
- **Electronics:** LED Bulb Pack (4), Mobile Charger, Bluetooth Speaker, Electric Kettle.
- **Clothing:** Men's Kurta, Women's Lawn Suit, Kids T-Shirt Pack, Winter Shawl.
- **Home & Kitchen:** Dinner Set 24pc, Non-Stick Pan, Bed Sheet Set, Water Bottle 1L.
- **Personal Care:** Shampoo 400ml, Face Wash, Hand Wash Pack, Body Lotion.

Each product has a realistic PKR price range in the build script. For example, the Dinner Set 24pc is priced
between PKR 6,500 and PKR 9,000 per unit, and the Water Bottle 1L between PKR 800 and PKR 1,300. These are
sample ranges, not real market prices.

The generator works like this:

- It creates 720 transactions with dates spread across 1 January to 30 June 2026.
- It picks a product at random from the 20-product catalogue.
- Quantity is weighted: most lines are 1 unit (55% weight), then 2 units (25%), 3 (10%), 4 (6%), and 5 (4%).
- Region is weighted: Punjab 38%, Sindh 24%, Khyber Pakhtunkhwa 18%, Islamabad 12%, Balochistan 8%.
- Channel is weighted: In-Store 55%, Online 30%, WhatsApp Order 15%.
- Unit price is a random whole number inside the product's range.
- Rows are then sorted by date, and Order IDs are assigned in that order, so `ORD-0001` is the earliest
  sale.

The full data dictionary is in `data/README.md`.

## 5. Architecture / pipeline

There is no server and no database in this project. The pipeline is short, and that is the point: an Excel
deliverable should be easy to open, check, and reuse.

The flow is:

1. `build_dashboard.py` generates the 720 sample transactions (seed 42).
2. The script writes the Data sheet: headers, rows, the Sales formula in every row, number formats, filters,
   frozen panes, and the `SalesData` Excel Table.
3. The script writes the Dashboard sheet: KPI formulas, the three summary tables, conditional formatting,
   print setup, and the two charts.
4. The script writes the README sheet with usage notes.
5. The script saves `BrightMart_Sales_Dashboard.xlsx` and prints the Python-side totals, so I can compare
   them against the workbook.

After that, Excel does all the work. When the workbook opens, Excel recalculates every formula from the Data
sheet. The Dashboard never stores a typed total, so the Dashboard and the Data sheet cannot drift apart.

For a real shop, the pipeline is even shorter: replace the sample rows on the Data sheet with real
transactions in the same columns, and the Dashboard updates by itself. The formulas cover rows 2 to 721 (720
rows). A longer file needs the formula ranges extended, for example `I2:I721` to `I2:I1501`, and the
`SalesData` table resized to match. The README explains this step.

Tools used:

- Microsoft Excel (any recent version) for the deliverable itself.
- Python with openpyxl 3.1.2 for the build script only. This is the single entry in `requirements.txt`.

## 6. Database design

This project has no database, and I will not pretend otherwise. The storage layer is one Excel Table,
`SalesData`, on the Data sheet.

That is a deliberate choice for this size of problem. A shop with a few hundred or a few thousand orders
does not need a database server. One clean table with one row per order, consistent columns, and
formula-driven totals is easier for the owner to open, filter, and hand to someone else.

The "schema" is the 9-column layout in section 4. The rules that keep it clean are:

- Order ID is unique in the sample and never blank.
- Order Date is a real Excel date, not text, so month formulas work.
- Product, Category, Region, and Channel use fixed lists of values, so `SUMIF` and `COUNTIF` group them
  correctly.
- Quantity and Unit Price are whole numbers.
- Sales is always a formula, so a line total can never disagree with its quantity and price.

The honest limit is size. Past roughly 10,000 rows, or when several people need to enter data at the same
time, a database with a tool like Power BI is the right next step. I say this in the README too.

## 7. Transformation & analysis logic

All analysis logic lives in Excel formulas on the Dashboard. Here is exactly what each part does. In the
formulas below, `N` is 721, the last data row.

### Line totals (Data sheet)

Every Sales cell is a formula:

```text
Sales (PKR) = Quantity × Unit Price (PKR)
```

For example, cell I2 contains `=G2*H2`. There are 720 such formulas, one per row. No Sales value is typed.

### KPIs (Dashboard)

- **Total Sales** = `SUM(Data!I2:I721)` — the sum of all line totals.
- **Total Orders** = `COUNTA(Data!A2:A721)` — the count of Order IDs. This equals the order count because
  each ID appears once in the sample.
- **Average Order Value** = Total Sales ÷ Total Orders, wrapped in `IF` so it shows 0 instead of an error
  when there are no orders.
- **Total Units Sold** = `SUM(Data!G2:G721)`.
- **Best Category** = `INDEX`/`MATCH` on the category table: find the maximum sales value in the category
  table, then return the category name next to it.
- **Best Product** = the same `INDEX`/`MATCH` pattern on the product table.

### Monthly summary

Each month row holds the first day of the month as a real date (formatted as "Jan 2026" and so on). The
formulas use `COUNTIFS` and `SUMIFS` with a date window: on or after the first of the month, and before the
first of the next month (`EDATE` adds one month). This gives orders, units, and sales per month. Share of
sales is the month's sales divided by Total Sales.

### Category and product tables

These use `COUNTIF` and `SUMIF` on the Category or Product column: count the rows that match, sum the units
that match, sum the sales that match. Share of sales is again the row's sales divided by Total Sales.

The product table lists products in ranked order. I computed that order in Python from the sample data when
building the workbook. The values in the table are live formulas, but the row order itself is fixed. If real
data replaces the sample, the numbers update and Best Product still finds the true maximum, but the rows do
not re-sort themselves. Section 12 notes this limit.

### Charts and formatting

The monthly column chart plots the monthly table's Sales column against the month labels. The category bar
chart plots the category table's Sales column against the category names. The category sales column also has
a data-bar conditional format. Money cells use the `#,##0` number format, shares use `0.0%`, and dates use
`yyyy-mm-dd` on the Data sheet.

One behaviour worth stating plainly: filtering the Data sheet only changes which rows you see. The Dashboard
formulas use `SUM`, `SUMIF`, and `SUMIFS`, not `SUBTOTAL`, so the KPIs always cover all 720 rows, filtered
or not. That is the correct behaviour for a headline dashboard, but the owner should know the filter does
not change the totals.

## 8. Outputs

The outputs of this project are:

1. **`BrightMart_Sales_Dashboard.xlsx`** — the deliverable workbook with Dashboard, Data, and README sheets.
   This file is in the repo, so a visitor can download and open it directly.
2. **`screenshots/dashboard.png`** — a render of the Dashboard sheet showing the KPIs, tables, and both
   charts.
3. **`screenshots/data-sample.png`** — a render of the Data sheet showing the `SalesData` table and the
   formula-driven Sales column.
4. **`build_dashboard.py`** — the reproducible build script. Running it regenerates the workbook with the
   same seeded sample data and prints the verified totals.
5. **`README.md`** — the project overview, findings, and usage steps.
6. **`data/README.md`** — the data dictionary.
7. **`PACKAGE-NOTE.md`** — how this build is sold as a freelance package: tiers, prices, delivery times, and
   what the buyer sends.

The screenshots were rendered from the live workbook, so the values in them are the workbook's own formula
results, not numbers I typed into an image.

## 9. Data-quality checks

This project has no separate checks script. Instead, I verified the workbook in three independent ways, and
all three agree.

First, the build script prints Python-side totals computed directly from the generated rows: sales, units,
orders, best category, best product, and monthly sales. These come from the source data, before Excel sees
anything.

Second, the workbook was recalculated outside Excel (LibreOffice headless recalculation), and every KPI,
monthly total, category total, and product total was read back. The monthly, category, and product tables
each sum to the same PKR 3,469,346 as the Total Sales KPI. The monthly order counts sum to 720. There were
no formula errors.

Third, for this documentation, I reopened the workbook and recomputed the headline numbers from the Data
sheet rows myself: 720 rows, total sales PKR 3,469,346, total units 1,262, average order value PKR 4,818.54
(shown rounded as PKR 4,819), and 1.75 units per order. I also confirmed that all 720 Sales cells contain
formulas of the form `=G<row>*H<row>`, that there are no duplicate Order IDs, that quantities run from 1 to
5, and that the date range is 2026-01-03 to 2026-06-30.

The sample data itself is clean by construction: no blank cells, no duplicate Order IDs, no negative
quantities or prices. Real shop data is rarely this clean, which is why the package tiers include basic
tidying of the buyer's file before the dashboard is built.

## 10. How to run / reproduce

To use the dashboard:

1. Clone or download this repo.
2. Open `BrightMart_Sales_Dashboard.xlsx` and start on the Dashboard sheet.
3. To explore the data, go to the Data sheet and filter by Category, Region, or Channel. For one-click
   filtering, click inside the `SalesData` table and use Insert → Slicer in Excel.
4. To reuse it for a real shop, replace the Data rows with real transactions in the same columns. Keep the
   Sales formulas. If the real file has more than 720 rows, extend the Dashboard formula ranges and resize
   the `SalesData` table.
5. To rebuild the sample workbook from scratch, run `pip install -r requirements.txt`, then `python3
   build_dashboard.py`. It regenerates the workbook with the same seeded data and prints the totals to check
   against.

## 11. Results

These results describe the SAMPLE data only. They show the kind of answers the dashboard gives, not facts
about any real shop.

Headline numbers:

| Measure | Value |
|---|---:|
| Total sales | PKR 3,469,346 |
| Total orders | 720 |
| Total units sold | 1,262 |
| Average order value | PKR 4,819 |
| Units per order | 1.75 |
| Best category | Home & Kitchen (PKR 1,112,961) |
| Best product | Dinner Set 24pc (PKR 500,289) |
| Best month | March 2026 (PKR 659,012) |

Monthly summary:

| Month | Orders | Units | Sales (PKR) | Share |
|---|---:|---:|---:|---:|
| Jan 2026 | 111 | 209 | 604,098 | 17.4% |
| Feb 2026 | 101 | 177 | 526,143 | 15.2% |
| Mar 2026 | 130 | 224 | 659,012 | 19.0% |
| Apr 2026 | 115 | 188 | 521,107 | 15.0% |
| May 2026 | 129 | 235 | 630,321 | 18.2% |
| Jun 2026 | 134 | 229 | 528,665 | 15.2% |

Category summary:

| Category | Orders | Units | Sales (PKR) | Share |
|---|---:|---:|---:|---:|
| Home & Kitchen | 143 | 267 | 1,112,961 | 32.1% |
| Clothing | 149 | 267 | 847,594 | 24.4% |
| Electronics | 134 | 250 | 746,376 | 21.5% |
| Groceries | 140 | 233 | 449,223 | 12.9% |
| Personal Care | 154 | 245 | 313,192 | 9.0% |

The top five products by sales are Dinner Set 24pc (PKR 500,289, 14.4% of all sales), Bluetooth Speaker (PKR
323,339), Bed Sheet Set (PKR 298,747), Women's Lawn Suit (PKR 275,319), and Non-Stick Pan (PKR 260,313). The
full ranked list of 20 is on the Dashboard.

Three findings I draw from the sample:

1. **Home & Kitchen drives the shop.** It is 32.1% of all sales, and one product, the Dinner Set 24pc, is
   14.4% on its own. A stock-out there hurts more than anywhere else, so that set should be kept in stock
   first.
2. **March is the peak and April is the dip.** March sales are PKR 659,012 across 130 orders. April falls to
   PKR 521,107. That is a swing of about 26.5% from April up to March. Before calling it a trend, the owner
   should check what changed in April: stock, pricing, or footfall.
3. **Baskets are small and sales are store-led.** Average order value is PKR 4,819 on 1.75 units per order.
   In-Store is 56.1% of sales (PKR 1,947,564), Online is 30.5% (PKR 1,057,482), and WhatsApp Order is 13.4%
   (PKR 464,300). Punjab is the top region at 34.0% (PKR 1,179,254). In this sample, growing basket size
   with bundles and add-ons looks like a faster lever than chasing more orders, and WhatsApp ordering has
   room to grow.

My recommendation, as written in the README: protect the Dinner Set 24pc first, then grow basket size, then
grow WhatsApp ordering as the cheapest channel to expand.

## 12. Limitations & honest notes

- **Demo data only.** BrightMart Retail is fictional. Every number in this document comes from seeded sample
  transactions. No real shop is described.
- **Six months is short.** Jan–Jun 2026 shows seasonality only roughly. A full 12 months would separate a
  real trend from a one-off dip like April. There is no year-on-year view.
- **No targets.** The sample has no sales targets, so there is no targets-vs-actual view. That is part of
  the Premium package tier when a buyer supplies targets.
- **One row per order.** Total Orders uses `COUNTA` on Order ID. In this sample each ID appears once, so it
  counts orders. If a real file has multi-line orders with a repeated ID, `COUNTA` would count lines, not
  orders, and average order value would need a different formula.
- **Fixed formula ranges.** Dashboard formulas cover Data rows 2 to 721. Rows added beyond 721 are not
  counted until the ranges and the `SalesData` table are extended.
- **Product order is fixed.** The product table's row order comes from the sample data. Values update with
  new data, and Best Product stays correct, but the rows do not re-sort themselves.
- **Filters do not change totals.** Filtering the Data sheet is for viewing rows. The KPIs always cover all
  rows in the formula range, because the formulas are `SUM`/`SUMIF`/`SUMIFS`, not `SUBTOTAL`.
- **Slicers are not pre-built.** The owner adds them in Excel from the `SalesData` table. The steps are in
  the workbook README sheet.
- **No profit view.** The sample has selling prices only, no cost prices, so this dashboard shows sales, not
  margin.
- **Excel has a size limit.** At this scale Excel is the right tool. Past roughly 10,000 rows, or with
  several people entering data, a database plus Power BI is the honest next step.

## 13. File structure

Files in this repo:

```text
p1-excel-sales-dashboard/
├── BrightMart_Sales_Dashboard.xlsx   The deliverable workbook (Dashboard, Data, README)
├── build_dashboard.py                Regenerates the workbook (seed 42) and prints totals
├── README.md                         Project overview, findings, usage steps
├── DOCUMENTATION.md                  This document
├── PACKAGE-NOTE.md                   Freelance package tiers for this build
├── requirements.txt                  openpyxl==3.1.2 (build script only)
├── LICENSE                           Licence file
├── .gitignore                        Ignores Python cache and Excel temp files
├── data/
│   └── README.md                     Data dictionary for the Data sheet
└── screenshots/
    ├── dashboard.png                 Render of the Dashboard sheet
    └── data-sample.png               Render of the Data sheet
```

There are no other files in the repo. The workbook, the build script, and the screenshots are all included,
so a visitor can open the dashboard, read how it was built, and rebuild it without asking me for anything.

---

Written by Muhammad Hashir. Sample project on demo data; the method and the template are the real
deliverable.
