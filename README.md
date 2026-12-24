# Inventory & Stock Management Dashboard

**Portfolio project by Lakshay Kumar** · Excel, Python, openpyxl and GitHub Actions.

## Objective
A practical inventory-control dashboard demonstrating stock visibility, reorder monitoring, supplier reference data, stock movement tracking and illustrative inventory valuation.

## Dashboard features
- KPI cards: SKU count, units on hand, inventory value, reorder-required SKUs and average lead time.
- Inventory value and units on hand by category.
- Stock-status doughnut chart and SKU-level reorder watchlist.
- Inventory master with calculated stock value, safety gap and stock status.
- Stock movement register, supplier directory, analysis summaries and metric definitions.
- Excel tables, filters, frozen headers, number formats and low-stock highlighting.

## Data transparency
**All inventory and supplier data is synthetic sample data**, created for portfolio demonstration. It does not represent a real company or operational inventory. The illustrative snapshot date is 30 June 2026. The movement register contains generated sample IN/OUT records. Values must not be presented as real business results or purchasing advice.

## Download
[Inventory_Stock_Management_Dashboard.xlsx](Inventory_Stock_Management_Dashboard.xlsx)

## Rebuild
```bash
python -m pip install -r requirements.txt
python build_inventory_workbook.py
```
The script validates unique SKUs, non-negative stock, and workbook structure (six sheets, three charts and Excel tables).

## Metric definitions
- Inventory value = stock on hand × unit cost.
- Reorder required = stock on hand ≤ reorder level.
- Safety gap = stock on hand − reorder level.
- Average lead time = mean of illustrative SKU lead-time values.

## Limitation
This is a static Excel portfolio demonstration, not a live inventory application. The generated workbook uses Excel tables and charts; native PivotTable slicers are not embedded.
