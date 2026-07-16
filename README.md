# Advance-Spreedsheet

# Advanced Spreadsheet Dashboard

An Excel-based sales analytics and financial forecasting dashboard built for a fictional wholesale business selling five product lines (Megawidget, Hyperwotsit, Ultrathing, Gigastuff, Superwossname). The workbook covers the full pipeline from raw, messy source data to a fully interactive, VBA-driven dashboard with cash flow forecasting and scenario analysis.

**Author:** Adi Narayana Reddy Nallamilli (230417001)

## Overview

The project takes a raw sales extract (imported from Access) and turns it into a decision-support tool for management. It answers three core business questions:

1. What are historical sales and profit trends by product, region, and time period?
2. If the company takes out a £650,000 loan to fund a new factory, what does the projected cash flow look like — and what changes (loan term, price) make it feasible?
3. How would switching from a per-item delivery charge to a flat-rate delivery charge, combined with a volume discount scheme, affect profit?

## Workbook Structure

| Sheet | Purpose |
|---|---|
| `DashBoard` | Main interactive dashboard with slicers, KPIs, and navigation buttons |
| `Data` | Cleaned and enriched raw sales data (protected via VBA) |
| `Key Performance Indicator` | Summary KPIs |
| `Monthly Sales by Product` | Pivot table + chart of monthly sales for Hyperwotsit, Gigastuff, Superwossname |
| `Sales by Region for Megawidget` | Pivot table + chart of Megawidget sales by postcode area (CW, HS, WC, WS) |
| `Summary` | Cash flow forecast for the proposed factory loan |
| `Feasible Solution` | Scenario analysis: increased loan term, increased price, and both combined |
| `Projected Sales and Profits with...` | 2023 sales/profit projection under the flat-rate delivery + discount scheme |

## Data Cleaning

The raw dataset was imported from Access and cleaned to remove inconsistencies before analysis:

- **Import:** Loaded via Data → Get Data → From Access; column widths adjusted for readability.
- **Blanks/zeros:** Blank rows removed using Find & Select → Go To Special → Blanks; `Quantity` column checked for zero values (none found). Order date reformatted to strip erroneous time components.
- **Whitespace:** Leading/trailing/double spaces stripped using `TRIM` and `PROPER`, recorded as the `Clean_Data` macro.
- **Gender standardisation:** Normalised with `=UPPER(LEFT(A1,1))`, with data validation added so only `F`/`M` can be entered going forward.
- **Address expansion:** Abbreviated street types (St, Ave, Sq, Rd, Bldgs, Plc, Gdns, Crt) expanded to full words using conditional `SEARCH`/`REPLACE`/`FIND` formulas, with `SUBSTITUTE` used to fix stray characters (e.g. `?`, `'S` → `'s`).
- **Duplicates:** Removed using Excel's built-in Remove Duplicates tool.

## Data Enrichment & Analysis

- **Year/Month extraction:** `=TEXT([@[Order Date]],"mmm")` / `"yyyy"` to support monthly/annual aggregation.
- **Product lookup table:** A reference table of product code, item name, unit cost, and case size, joined to the raw data via `VLOOKUP` to derive `Item`, `Cost`, and `Case Size` per row.
- **Total cost/case size:** Calculated per order as `Case Size × Quantity` and `Cost × Total Case Size`.
- **Monthly sales by product:** Pivot table (Product/Item in rows, Month in columns, Total Cost in values, Year in filter) visualised as a clustered bar chart.
- **Sales by region (Megawidget):** Pivot table (Postcode Area in columns, Month in rows, Total Cost in values, Product in filter) visualised as a line chart across CW, HS, WC, and WS regions.

## Cash Flow Forecast

Models a proposed £650,000 loan (10-year term, 4.3% interest) to fund a new factory, assuming 2023 sales follow the 2022 pattern.

- **Monthly sales by product:** `SUMIFS` pulling matching 2022 sales for the given product/month.
- **Loan repayment:** `=PMT(rate/12, term*12, -principal)`
- **Total income:** Product sales + government grant
- **Manufacturing costs:** Modelled at 75% of sales
- **Net cash flow:** Total income − total expenses

Includes supporting charts (income vs. expenses, net cash flow over time, expense category breakdown) and conditional formatting to flag negative cash flow months in red.

### Feasibility Scenarios
Since the base case shows cash flow turning negative later in the year, three alternative scenarios are modelled:
- Increasing the loan term
- Increasing the sale price
- Increasing both loan term and price

## Delivery & Discount Scenario Analysis

Compares the existing per-unit delivery charge (£0.50/quantity) against a proposed flat rate (£14.95/order), plus a volume-based discount scheme:

- 3% discount on orders over 20 cases
- 5% discount on orders over 50 cases
- 7% discount on orders over 100 cases

`IF` logic determines the applicable discount rate, and total cost/profit are recalculated under both delivery models. December 2022 sales are used as the baseline, with a 5% month-on-month sales growth assumption projected through the whole of 2023 to estimate cumulative cash flow and profit.

## VBA & Automation

- **`ProtectWorksheet` / `UnprotectWorksheet`:** Password-protects the `Data` sheet against accidental edits while still allowing filtering, sorting, and pivot table use; unprotect routine included for maintainers. Triggered via buttons on the dashboard.
- **`ApplyConditionalFormatting`:** Clears any existing rules and applies green/red formatting to the net cash flow row so profit/loss is immediately visible whenever loan term or interest rate assumptions are changed.
- **`Clean_Data` macro:** Automates trimming and proper-casing of text fields across the dataset.
- **Navigation macros:** `To_Summary_Workbook`, `To_Feasible_Solution_Workbook`, etc., allow one-click navigation between sheets from the dashboard.

## Data Validation

- **Order Date:** Restricted to between 01-01-2020 and 31-12-2022, with a custom error message, to prevent the null/out-of-range time values seen in the raw data.
- **Gender:** Restricted to a single letter entry to prevent inconsistent free-text values (e.g. "fem", "mm") from being entered.

## Interactivity (Slicers)

| Slicer | Connected Reports |
|---|---|
| Product | Monthly Sales by Product, Total Sales (2020–2022), Total Profit (2020–2022) |
| Year | Monthly Sales by Product, Total Sales (2020–2022), Total Profit (2020–2022), Monthly Sales by Region for Megawidget |
| Post Code Area | Monthly Sales by Product, Total Sales (2020–2022), Total Profit (2020–2022) |

## Testing

A structured test plan was used to validate the workbook before delivery, covering slicers, macros/VBA, formula accuracy, dashboard layout, data cleaning integrity, pivot table calculations, loan repayment (PMT) calculations, sales growth projections, and data validation. All test cases passed — see `Test_Plan.docx` for the full test log.

## Repository Contents

```
├── Advance_Spreedsheet.xlsm       # Main Excel workbook (macro-enabled)
├── Course_Work_Documentation.pdf  # Full write-up of methodology and formulas
├── Test_Plan.docx                 # Test plan and results log
└── README.md
```

## Getting Started

1. Download `Advance_Spreedsheet.xlsm` and open it in Excel (macros must be enabled for full functionality — VBA is used for worksheet protection, conditional formatting, data cleaning, and navigation).
2. Start on the `DashBoard` sheet and use the Product, Year, and Post Code Area slicers to filter the reports.
3. Use the navigation buttons to jump to the `Summary` (cash flow forecast) and `Feasible Solution` sheets to explore loan/pricing scenarios.
4. The `Data` sheet is protected by default; use the unprotect button/macro (password: as set in VBA) if you need to inspect or edit the underlying data.

## Tools Used

- Microsoft Excel (Pivot Tables, Power Query/Get Data, Slicers, Conditional Formatting, Data Validation)
- VBA (worksheet protection, conditional formatting automation, macros, navigation)
