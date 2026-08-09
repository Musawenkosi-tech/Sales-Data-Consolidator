# Sales-Data-Consolidator
A Python pipeline that consolidates retail sales data from multiple mismatched systems  different POS exports, different date formats, different product codes into one clean, automated Excel report.

## The Problem

A retail business selling through multiple channels two physical stores on different POS systems, plus an online store, ended up with sales data that looks nothing alike across sources. Normally, someone has to manually reconcile these every reporting period  slow, and easy to get wrong with all the missed duplicates, mistyped totals, silently dropped rows:

| Source | Date Format | Product Field | Price Format |
|---|---|---|---|
| Store A POS | `31/06/2026` | `SKU: CT-BLK-M` | `18.99` |
| Store B POS | `2026-06-01` | `Item Code: APP-1001` | `"$18.99"` (text) |
| Online Store | `06-01-2026` | `sku: classic-tee-blk` | `18.99` |


## What This Does

- Reads sales exports from multiple sources automatically (CSV and Excel)
- Standardizes inconsistent date formats and price formatting across sources
- Maps each source's product codes to one shared, canonical product name
- Removes true duplicate transactions like  accidental double-scans without touching legitimate repeat sales
- Detects and logs data-quality issues instead of silently dropping them:
  - Rows with unparseable/invalid dates
  - Rows with missing quantity or price
  - Product codes that don't match any known product
- Correctly nets out returns like negative quantities against revenue
- Produces a single, multi-sheet Excel report: summary metrics, revenue by product, revenue by store/channel, top products, and a dedicated "Data Issues Found" sheet listing anything that needed attention
- Ships with a `.bat` launcher so it can be run with a single double-click — no Python knowledge required to use it

## Tech Stack

- **Python** / **pandas** — data cleaning, transformation, aggregation
- **openpyxl** (via pandas) — multi-sheet Excel report generation
- **Windows Batch script** — one-click execution for non-technical users

## Project Structure

```
sales-data-consolidator/
├── raw_data/
│   ├── store_a_pos_export.csv
│   ├── store_b_export.xlsx
│   └── online_orders.csv
├── automate_sales_report.py     # main pipeline
├── run_report.bat               # one-click launcher
└── Sales_Report.xlsx            # generated output
```

## How It Works

1. **Load** each source file (CSV or Excel, handled automatically)
2. **Standardize** — parse each source's date format explicitly, normalize price fields, rename columns to a shared schema
3. **Map products** — translate every source's product code to one canonical product name via a shared lookup table
4. **Combine** — stack all sources into one table, then remove exact duplicate transactions
5. **Flag data issues** — invalid dates, missing values, and unmapped products are detected, logged with specifics, and excluded from revenue calculations rather than silently dropped or guessed at
6. **Report** — generate a formatted, multi-sheet Excel workbook with summary metrics and a full issues log

## Running It

**Non-technical / one-click:**
Double-click `run_report.bat`. A window will open, run the pipeline, and close automatically once the report is generated.

**From source:**
```bash
pip install pandas openpyxl
python automate_sales_report.py
```

New data each period just needs to be dropped into `raw_data/` — no code changes required.

## Sample Output

The generated `Sales_Report.xlsx` includes:
- **Summary** — total net revenue, transaction count, returns count/value
- **Revenue by Product** / **Revenue by Store** — grouped totals
- **Top Products** — best performers by revenue
- **Data Issues Found** — any invalid dates, missing values, or unrecognized product codes encountered, with enough detail to trace back to the source row

## Why This Approach

Rather than silently dropping or guessing at bad data, this pipeline treats data quality as a first-class concern: every row that can't be trusted is flagged, logged with specifics, and excluded from totals  while everything that's usable still gets processed normally. The result is a report a business owner can trust, plus a clear record of anything that needs manual follow-up.

## About This Project

Built as a self-directed learning project to develop practical pandas and data-automation skills, with the goal of offering this as a freelance service to small retail businesses looking to automate recurring manual reporting work.
