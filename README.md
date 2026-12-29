# BatchOps | Sales data automation

**Turn inconsistent spreadsheets into clean, traceable reports.**

Independent portfolio demonstration using fictional sales orders. BatchOps is a local Python command-line tool: no backend, network connection or API is required.

## Features

- Consolidate CSV and XLSX exports with different headers and delimiters.
- Normalize dates, quantities, prices and currencies; preserve source filename, sheet and row.
- Detect exact duplicates, conflicting order IDs, missing fields and invalid values.
- Export a formatted Excel workbook, charts, cleaned CSV, exception CSV and a JSON audit manifest.
- Separate currency totals; no exchange-rate conversion. Original files are never modified.

## Previous sample execution

Three fictional source files (22 rows) produced **17 accepted orders** and **5 exception entries**. EUR sales: 6,998.00; USD sales: 1,845.50. Conflicting records were excluded pending review and exact duplicates were retained only once.

## Run locally

Requires Python 3.10+ and openpyxl.

```sh
python -m pip install "openpyxl>=3.1,<4"
python batchops.py your-input-folder --output results/new-run
```

Use a new output directory. CSV and XLSX inputs are supported. You can also pass a list of individual input files.

### Example CSV input

```csv
Order ID,Date,Product,Region,Quantity,Unit Price,Currency
SO-1101,2026-12-01,Desk Lamp,North,12,39.50,EUR
SO-1102,2026-12-02,Notebook,North,40,8.75,EUR
```

## Report files

| File | Purpose |
| --- | --- |
| batchops-report.xlsx | Summary, clean orders, exceptions, and input audit |
| clean-orders.csv | Normalized records and source references |
| exceptions.csv | Rejected values and reasons for review |
| run-manifest.json | Row counts, currency totals and input SHA-256 fingerprints |

Dates should be ISO YYYY-MM-DD or DD.MM.YYYY. Quantity must be a positive whole number. Prices use a decimal point. Each row needs a unique order ID; line-item exports need unique line IDs.

This is a batch-processing demonstration, not accounting advice or a live integration.
