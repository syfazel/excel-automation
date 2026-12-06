# Excel Automation: messy sales CSVs → clean Excel report

A Python tool that takes **messy CSV exports from different systems** (shops, web store, POS, invoices), cleans and merges them, and produces a **ready-to-send Excel report** with KPIs, a pivot table, a chart and conditional formatting. One command replaces hours of copy-paste every month.

| Before | After |
|---|---|
| ![Before](docs/before-messy-csv.png) | ![After](docs/after-excel-summary.png) |

## Problem it solves
Real exports never match: one file uses `dd/mm/yyyy`, another `yyyy-mm-dd`; one writes `$1,234.50`, another `1234,50 USD`; headers differ (`Qty` / `quantity` / `Units`); names come in random case and spacing; there are duplicates, blank lines, refunds and broken rows. Cleaning this by hand in Excel is slow and error-prone. This script does it the same way every time and **logs every row it rejects**, so nothing disappears silently.

## Features
- Reads any number of CSV files from a folder; **auto-detects the delimiter** (`,` `;` tab `|`)
- **Column mapping** with synonyms (`Invoice No` / `order_id`, `Units` / `qty`, `Price (USD)` / `unit_price` …) → one schema
- Cleans text (spaces, case), **one consistent product name per SKU**, upper-case SKUs, channel names
- Parses **dates** in several formats (rejects impossible ones like 31/02) and **money** in US or European style (`$1,234.50`, `1234,50 USD`, `€ 3.000,00`)
- Removes exact **duplicates** and **blank rows**; rejects rows with bad date / quantity / price / SKU
- **Issues sheet**: every removed or rejected row with file name, row number and reason
- Refunds (negative quantities) kept and highlighted red
- Excel report (XlsxWriter):
  - **Summary**: KPI row (net revenue, orders, units, average order value, refunds), **month × channel pivot** with totals and a 3-colour scale, **column chart**, top products with **data bars**, sales reps with colour scale; print-ready on one landscape page
  - **Clean Data**: Excel table with filters, money formats, frozen header, refunds in red
  - **Issues**: audit trail of every rejected row
- Optional `--clean-csv` to also export the merged clean data
- Includes a generator of realistic **synthetic** messy data, so you can try it without real files

## How to run
Requirements: Python 3.10+.
```bash
python3 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt

python generate_sample_data.py                 # creates ./input with 3 messy CSVs (synthetic)
python report.py --clean-csv output/clean_sales.csv
# your own files:
python report.py --input path/to/csv_folder --output reports/november.xlsx
```
New column names in your files? Add them to `SYNONYMS` at the top of `report.py`.

## Sample output
![Terminal run](docs/terminal-run.png)

- [`sample_output/input_messy/`](sample_output/input_messy/): the 3 messy source files (379 raw rows)
- [`sample_output/sales_report.xlsx`](sample_output/sales_report.xlsx): the finished report (368 clean rows; 3 duplicates, 4 blank rows and 4 bad rows removed and listed on the Issues sheet)
- [`sample_output/clean_sales.csv`](sample_output/clean_sales.csv): merged clean data

All sample data is **synthetic** (generated with a fixed seed); no real company data.

## Tests
```bash
python -m pytest -q      # 15 tests, no network
```
Covers: money and date parsing (US/EU formats, impossible dates), column mapping, duplicate/blank/bad-row handling, one name per SKU, **revenue reconciled against an independent re-computation from the raw files**, refunds, Excel structure (sheets, chart, conditional formats, table, pivot total = data total), CLI end-to-end.

## Tech stack
Python 3, pandas, XlsxWriter (report), openpyxl (tests), pytest.

## License
MIT © 2026 Mikel
