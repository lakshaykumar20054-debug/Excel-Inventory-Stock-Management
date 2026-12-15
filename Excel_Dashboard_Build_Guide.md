# Excel Dashboard Build Guide — Inventory & Stock Management

This guide turns `inventory_data.csv` into an Excel analysis and dashboard. The source contains 20 synthetic stock records, not live inventory data.

## Workbook structure
Create four worksheets: `Inventory_Data`, `Analysis`, `Dashboard`, and `Read_Me`. Import the CSV into `Inventory_Data`, select the range, press **Ctrl+T**, confirm headers, and name the Excel Table **Inventory**.

## Calculated columns
Add these columns to the Inventory table:
- Stock Value: `=[@Stock_On_Hand]*[@Unit_Cost]`
- Stock Status: `=IF([@Stock_On_Hand]<=[@Reorder_Level],"REORDER","OK")`
- Safety Gap: `=[@Stock_On_Hand]-[@Reorder_Level]`

Format Stock Value as currency. Apply conditional formatting to Stock Status to make REORDER easy to identify.

## KPI cards
On `Dashboard`, create:
- SKU Count: `=COUNTA(Inventory[SKU])`
- Units on Hand: `=SUM(Inventory[Stock_On_Hand])`
- Total Stock Value: `=SUM(Inventory[Stock Value])`
- Reorder Items: `=COUNTIF(Inventory[Stock Status],"REORDER")`
- Average Lead Time: `=AVERAGE(Inventory[Lead_Time_Days])`

Expected sample baseline: 20 SKUs, 1,015 units on hand, stock value **1,389,630**, 7 reorder items and average lead time **9.2 days**.

## Analysis tables and charts
Create PivotTables on `Analysis`:
1. Stock by Product: Rows = Product; Values = Sum of Stock_On_Hand. Add a horizontal bar chart.
2. Stock vs Reorder Level: Rows = Product; Values = Sum of Stock_On_Hand and Sum of Reorder_Level. Add a clustered chart.
3. Stock Status: Rows = Stock Status; Values = Count of SKU. Add a doughnut chart.
4. Stock Value by Category: Rows = Category; Values = Sum of Stock Value. Add a column chart.

Move charts to Dashboard. Sort the product analysis by Safety Gap ascending to highlight replenishment risks.

## Interactive filters
Insert slicers for **Category** and **Supplier**. Connect each slicer to relevant PivotTables using Slicer → Report Connections. Test selections and clear filters. See Microsoft's [slicer guide](https://support.microsoft.com/en-us/excel/get-started/use-slicers-to-filter-data).

## Suggested dashboard layout
- Top: title and subtitle
- First row: SKU Count, Units on Hand, Stock Value, Reorder Items, Average Lead Time
- Middle: Stock by Product and Stock vs Reorder Level
- Bottom: Stock Status and Stock Value by Category
- Side: Category and Supplier slicers

Use a dark navy background with teal accents, consistent currency formatting and clear labels. Hide gridlines on Dashboard.

## Business questions
Which SKUs are at or below reorder levels? Which product/category holds the highest stock value? Which suppliers have longer lead times? Which products have the smallest safety gap? Treat this sample as a learning exercise, not a purchasing recommendation.

## Refresh and quality checks
Add new rows inside the Inventory table, use **Data → Refresh All**, check for blank SKUs and invalid quantities, and test every slicer.

**File status:** This repository contains the source CSV and this build guide. This Markdown file is not an Excel workbook; a native `.xlsx` dashboard still needs to be generated.
