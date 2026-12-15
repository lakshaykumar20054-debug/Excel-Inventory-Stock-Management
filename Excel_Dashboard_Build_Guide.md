# Excel Dashboard Build Guide

The source dataset is `inventory_data.csv`. Convert the imported range to an Excel Table named **Inventory** (Ctrl+T).

## Calculated columns
- **Stock Value:** `=[@Stock_On_Hand]*[@Unit_Cost]`
- **Stock Status:** `=IF([@Stock_On_Hand]<=[@Reorder_Level],"REORDER","OK")`
- **Safety Gap:** `=[@Stock_On_Hand]-[@Reorder_Level]`

## KPI formulas
- SKU Count: `=COUNTA(Inventory[SKU])`
- Units on Hand: `=SUM(Inventory[Stock_On_Hand])`
- Total Stock Value: `=SUM(Inventory[Stock Value])`
- Reorder Items: `=COUNTIF(Inventory[Stock Status],"REORDER")`
- Average Lead Time: `=AVERAGE(Inventory[Lead_Time_Days])`

## Dashboard layout
1. Add KPI cards for SKU Count, Units on Hand, Stock Value, Reorder Items and Average Lead Time.
2. Add a bar chart for Stock on Hand by Product.
3. Add a comparison chart for Stock on Hand vs Reorder Level.
4. Add a doughnut chart for OK vs REORDER count.
5. Add slicers for Category and Supplier.

Apply conditional formatting to Stock Status (red for REORDER, teal/green for OK). Sort the product chart by lowest Safety Gap to highlight replenishment priorities.

Dataset is synthetic and for learning use only. This guide is not an actual workbook/dashboard file.
