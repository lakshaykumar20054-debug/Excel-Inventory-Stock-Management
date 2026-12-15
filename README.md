# Inventory & Stock Movement Analysis (Excel)

**Tools:** Python, pandas, Excel, openpyxl.

## Genuine dataset
- Source: UCI Machine Learning Repository — Online Retail
- DOI: https://doi.org/10.24432/C5BW33
- License: CC BY 4.0
- 541,909 historical transaction lines.

## Build the workbook
Install pandas and openpyxl, place the official UCI Online Retail.xlsx file in data/, then run: python build_inventory_workbook.py
The generator creates Inventory_Stock_Movement_Analysis.xlsx with product movement, units sold, order frequency, sales value, active months, monthly trend and country demand. GitHub Actions builds and publishes it automatically.

## Important limitation
This is sales transaction history, not a warehouse stock ledger. It does not contain current on-hand quantity, supplier lead time, reorder point or inventory cost. The workbook therefore measures historical product movement and demand velocity only; it does not claim to calculate stock availability or replenishment quantities.
