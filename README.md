# Excel Sales Dashboard

A beginner-friendly Excel portfolio project: 480 synthetic retail orders
from 2025, summarised in an Excel workbook where **every figure is a live
formula** — `SUMIF`, `COUNTIF`, `AVERAGEIF` and `VLOOKUP` — plus an
offline web dashboard and a small Python script that independently
recomputes the same numbers from the raw CSV.

**Author:** MD Ashraful Islam Anik — ICT student in Malta

> **Synthetic data:** every order in `data/sales.csv` is made up for
> learning purposes. The store names are real Malta locations
> (Birkirkara, Valletta, Sliema, St Julian's, Qormi) and the salesperson
> names are fictional; the sales figures do not describe a real business.

## Headline results

| Metric | Value |
| --- | ---: |
| Total revenue | **€33,581.85** |
| Total orders | **480** |
| Units sold | **915** |
| Average order value | **€69.96** |
| Average unit price | **€36.70** |
| Top category | Sports — €9,624.76 (28.7% of revenue) |
| Top store | Valletta — €8,416.75 (25.1% of revenue) |
| Top product | Running Shoes — €6,559.18 from 38 orders |
| Best month | December 2025 — €4,473.82 from 55 orders |

A few observations (full detail in `analysis/insights.md`):

- **Sports** is the largest category (€9,624.76), driven by Running
  Shoes (€79.99), the top product by revenue. Electronics is second
  (€8,868.54) and has the highest average order value (€113.70) thanks
  to items like the Smart Watch (€129.99).
- **Beauty** brings in the least revenue (€2,392.17, 7.1%) despite 100
  orders, because its products are low-priced (average order €23.92).
- **Valletta** (€8,416.75) and **Birkirkara** (€8,265.78) are the two
  strongest stores; Qormi is smallest (€4,538.78) mainly because it has
  the fewest orders (64).
- **December** is the best month (€4,473.82), while March is the
  quietest (€1,287.54) — a seasonal pattern built into the synthetic
  data.
- The average order contains 1.91 units, so most customers buy one or
  two items at a time.

## What's in the workbook

Open `excel/sales_dashboard.xlsx`. It has four sheets:

### 1. Summary

The dashboard itself. Nothing here is typed in by hand — click any
figure to see its formula in the formula bar.

- **Headline KPIs** — total revenue, orders, units sold, average order
  value, average unit price, first/last order dates.
- **Revenue by category / store / month / salesperson** — four tables,
  each with Orders, Units, Revenue, Share of total, and Avg order
  columns, plus a Total row that ties back to the KPIs.
- **Product lookup demo** — type (or pick from the drop-down) a product
  name in the yellow cell and `VLOOKUP` returns its category and list
  price, while `COUNTIF`/`SUMIF` total its orders and revenue.
- Revenue columns use conditional formatting (a teal colour scale, and
  amber highlighting for any share above 20%). Currency cells are
  formatted as `€#,##0.00`, shares as percentages, and the title rows
  stay frozen while scrolling.

### 2. Sales_Data

The 480 raw orders: `order_id`, `date`, `product`, `category`, `store`,
`salesperson`, `quantity`, `unit_price`, `revenue`, and a `Month
(helper)` column. Two columns are formulas rather than typed values:

- **Revenue** — `=G2*H2` (quantity × unit price)
- **Month (helper)** — `=TEXT(B2,"yyyy-mm")`, turning each date into
  text like `2025-01` so the monthly table can use a simple `SUMIF`

Filter arrows are on, the header row is frozen, and rows are banded for
readability. Try filtering Store = Valletta, or edit a quantity and
watch the Summary sheet update.

### 3. Product_Lookup

The 20 products with their category and list price. This is the table
`VLOOKUP` searches — the product name sits in the first column, which
is how `VLOOKUP` requires its lookup table to be arranged.

### 4. How_to_Use

A plain-English guide to each sheet and formula, written for someone
opening the workbook for the first time, with small exercises to try.

## Formulas used

| Formula | Where | Example |
| --- | --- | --- |
| `SUM` | Total revenue / units KPIs | `=SUM(Sales_Data!I2:I481)` |
| `COUNTA` | Total orders KPI | `=COUNTA(Sales_Data!A2:A481)` |
| `AVERAGE` | Average order value KPI | `=AVERAGE(Sales_Data!I2:I481)` |
| `MIN` / `MAX` | First / last order dates | `=MIN(Sales_Data!B2:B481)` |
| `SUMIF` | Units & revenue per category/store/month/salesperson | `=SUMIF(Sales_Data!$D$2:$D$481,$A15,Sales_Data!$I$2:$I$481)` |
| `COUNTIF` | Orders per group | `=COUNTIF(Sales_Data!$D$2:$D$481,$A15)` |
| `AVERAGEIF` | Avg order per group | `=AVERAGEIF(Sales_Data!$D$2:$D$481,$A15,Sales_Data!$I$2:$I$481)` |
| `VLOOKUP` + `IFERROR` | Product category & price lookup | `=IFERROR(VLOOKUP($B$58,Product_Lookup!$A$4:$C$23,2,FALSE),"Product not found")` |
| `TEXT` | Month helper column | `=TEXT(B2,"yyyy-mm")` |
| Arithmetic | Revenue per order, share of total | `=G2*H2`, `=D15/$B$5` |

Notes for learners:

- The `$` signs lock a range (e.g. `$I$2:$I$481`) so a formula can be
  copied down a table without its ranges drifting.
- `FALSE` in `VLOOKUP` means "exact match" — essential when looking up
  product names. Wrapping it in `IFERROR` shows a friendly
  "Product not found" instead of `#N/A`.
- **XLOOKUP:** Microsoft 365 Excel also has `XLOOKUP`, which does the
  same job with clearer syntax, e.g.
  `=XLOOKUP($B$58,Product_Lookup!A4:A23,Product_Lookup!B4:B23,"Product not found")`.
  This workbook deliberately uses `VLOOKUP` so it also works in older
  Excel versions and LibreOffice Calc.

## Project structure

```text
excel-sales-dashboard/
├── README.md                  <- this file
├── index.html                 <- offline web dashboard
├── style.css
├── script.js                  <- canvas charts, no libraries
├── data/
│   └── sales.csv              <- 480 synthetic orders (2025)
├── excel/
│   ├── sales_dashboard.xlsx   <- the workbook (live formulas)
│   └── build_workbook.py      <- regenerates the workbook (openpyxl)
└── analysis/
    ├── analyze.py             <- recomputes KPIs from the CSV (stdlib only)
    └── insights.md            <- generated findings
```

## How to open and run

**Excel workbook** — just open `excel/sales_dashboard.xlsx` in Microsoft
Excel or LibreOffice Calc. Start on the Summary sheet, then read
How_to_Use.

**Web dashboard** — open `index.html` in any browser. It is fully
offline (plain HTML/CSS and canvas charts, no external libraries), and
its KPI cards, charts and tables show exactly the same numbers as the
workbook.

**Python analysis** — from the project root:

```bash
python3 analysis/analyze.py
```

This prints the headline KPIs and rewrites `analysis/insights.md`. It
uses only the Python standard library (`csv`, `collections`, `pathlib`).

**Rebuild the workbook** (optional, needs openpyxl):

```bash
pip install openpyxl
python3 excel/build_workbook.py
```

This regenerates `excel/sales_dashboard.xlsx` from `data/sales.csv`,
including all formulas, formatting, filters and conditional formatting.

## Skills demonstrated

- Excel: `SUMIF` / `COUNTIF` / `AVERAGEIF` breakdown tables, `VLOOKUP`
  with `IFERROR`, helper columns with `TEXT`, absolute references,
  number formatting (currency, %), conditional formatting, filters,
  frozen panes, data validation drop-downs, print setup.
- Data handling: a tidy CSV dataset with a documented schema, checked
  by an independent Python script.
- Python: standard-library CSV analysis; workbook generation with
  openpyxl.
- Web: semantic HTML, responsive CSS, and hand-drawn canvas charts with
  no external dependencies.

## Author

**MD Ashraful Islam Anik** — Diploma in Information and Communication
Technologies student in Malta, building a data-analysis portfolio.
