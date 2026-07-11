# AgroRetail — Sales & Inventory Performance Dashboard (Advanced Excel)

An end-to-end Excel analytics project built on a synthetic dataset of **900 transactions**
from a fictional agri-input distribution business operating across **10 districts of
Maharashtra**. The project simulates a real business scenario: a distributor selling
fertilizers, seeds, pesticides, and farm equipment through 8 sales reps, and needing a
single workbook to track revenue, profit, regional performance, and product demand.

📂 **File:** `AgroRetail_Sales_Dashboard.xlsx`

---

## Why this project

Most beginner Excel projects stop at a pivot table. This one is built the way a
distributor's MIS/reporting analyst would actually structure a working file: raw
transactional data kept separate from master data, all summary numbers computed live
with formulas (not typed in), and a single dashboard tab a manager can open and read in
under 10 seconds — with a district filter for a deeper look.

## Workbook structure

| Sheet | Purpose |
|---|---|
| **Dashboard** | KPI cards, district deep-dive selector, 4 charts |
| **Raw_Data** | 900-row transaction log (Excel Table, source of truth) |
| **Product_Master** | 16 products across 4 categories with cost/price/reorder level |
| **District_Master** | 10 districts, region mapping, annual revenue targets |
| **Summary_Analysis** | 5 formula-driven summary tables feeding the dashboard |

## How it was built

1. **Data generation** — Synthetic but realistic transaction data was generated
   programmatically (Python) covering FY 2025–26: date, district, product, category,
   sales rep, quantity, unit cost/price, and payment status. This mirrors how a real
   analyst would receive a data export from a POS or ERP system.

2. **Raw_Data sheet** — Loaded as a native **Excel Table** (`RawData`) so every summary
   formula and future row automatically stays in range. `Revenue`, `Cost`, and `Profit`
   are **calculated columns** (`=Qty*UnitPrice`, etc.) — nothing is hardcoded.

3. **Master tables** — `Product_Master` and `District_Master` hold reference data
   (cost, price, reorder level, regional revenue targets) used for lookups elsewhere in
   the workbook, the way a normalized mini-database would.

4. **Summary_Analysis sheet** — Five tables built entirely with **SUMIFS, COUNTIFS, and
   IFERROR**, aggregating the raw data by district, category, month, sales rep, and
   top-10 products. Every number here recalculates the instant Raw_Data changes.

5. **Dashboard sheet**:
   - **KPI cards** — Total Revenue, Total Profit, Total Orders, Average Order Value,
     Overall Profit Margin, and Overdue Payment count, each a live formula referencing
     Raw_Data directly.
   - **District deep-dive** — A data-validation dropdown (sourced from
     `District_Master`) drives an **INDEX/MATCH** lookup panel showing that district's
     revenue, profit, orders, and % of its annual target achieved.
   - **4 charts** — Revenue by District (bar), Monthly Revenue Trend (line), Revenue
     Share by Category (pie), Top 10 Products by Revenue (horizontal bar) — all wired
     to the Summary_Analysis tables so they update automatically.

6. **Formatting & data quality** — Conditional formatting flags overdue payments in red
   and adds data bars to the Revenue column; number formats are consistent
   (`#,##0` for currency, `0.0%` for ratios); the whole file was verified with a
   formula-recalculation pass to confirm **zero formula errors** across ~2,900 formulas.

## Excel skills demonstrated

- Excel Tables (structured, self-expanding ranges)
- SUMIFS / COUNTIFS / IFERROR / INDEX-MATCH
- Date-range aggregation (`SUMIFS` with `DATE()` boundaries) for monthly trends
- Data Validation (dropdown-driven interactivity)
- Conditional formatting (rule-based + data bars)
- Native Excel charts (bar, line, pie) linked to formula-driven ranges
- Dashboard design: KPI cards, single-screen layout, print-ready setup

## Notes

- All data is **synthetic**, generated for portfolio/demonstration purposes — it does
  not represent any real company.
- Built and verified with Python (`openpyxl`) for reproducibility, then checked for
  formula integrity in LibreOffice Calc before final export.

---

*Part of my data analytics portfolio, alongside AgroMart Analytics (SQL + Python +
Power BI capstone) — this project focuses specifically on advanced Excel as a
standalone business-reporting tool.*
