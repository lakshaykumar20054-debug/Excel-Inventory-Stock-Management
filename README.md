# Inventory & Stock Movement Analysis (Excel)

**Tools:** Python, pandas, openpyxl and Microsoft Excel.

## Genuine transaction dataset
This project uses the **UCI Online Retail** transaction dataset (541,909 source rows; CC BY 4.0), DOI: https://doi.org/10.24432/C5BW33.

The generated workbook analyzes historical product movement: units sold, order frequency, sales value, active months, monthly movement and country demand. It is **not** a live stock-on-hand system. The source does not contain warehouse balances, supplier lead times, reorder points or unit cost.

## Download the workbook
[Inventory_Stock_Movement_Analysis.xlsx](Inventory_Stock_Movement_Analysis.xlsx)

The workbook contains Dashboard, Product Movement, Monthly Trend, Country Demand and Read Me sheets, with two embedded charts on the Dashboard.

## Rebuild from source
```bash
python -m pip install pandas openpyxl
mkdir -p data
python -c "from urllib.request import urlretrieve; urlretrieve('https://archive.ics.uci.edu/ml/machine-learning-databases/00352/Online%20Retail.xlsx', 'data/Online Retail.xlsx')"
python build_inventory_workbook.py
```

The build script checks the expected 541,909 source rows and re-opens the generated workbook to validate its five sheets and two embedded charts.

## Separate sample inventory file
`inventory_data.csv` contains 20 **synthetic** stock records for practicing stock-on-hand, reorder-level and stock-value formulas. It is not the UCI dataset and must not be presented as genuine business inventory.

## Limitations
- Sales value = Quantity × UnitPrice; it is not profit or inventory valuation.
- Cancelled invoices and non-positive quantity/price lines are excluded from movement KPIs.
- No current inventory, reorder recommendation or supplier performance claim can be made from UCI Online Retail alone.


## Automated build status
GitHub Actions downloads the complete UCI source, rebuilds the workbook, validates all five sheets and both dashboard charts, and publishes the resulting `.xlsx` file. The 20-row `inventory_data.csv` remains clearly labeled synthetic practice data; it is not used to claim real inventory balances.
