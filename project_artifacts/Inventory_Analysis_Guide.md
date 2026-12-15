# Inventory Analysis Guide

Source: UCI Online Retail, https://archive.ics.uci.edu/dataset/352/online+retail (CC BY 4.0).

Import Online Retail.xlsx with Power Query. Create IsCancellation from InvoiceNo prefix C and LineSales = Quantity * UnitPrice. Keep returns separate. Group by StockCode and Description to calculate units sold, distinct invoices, sales value, first sale date and last sale date. Calculate average monthly units over active months.

Dashboard: distinct products, units sold, sales value, monthly unit trend, top products and country demand mix. Add Country and Month slicers.

Important: this source is transaction history, not a stock ledger. Do not invent on-hand stock, reorder level, lead time, supplier or inventory value. A real dated stock snapshot is required for those measures. This repository currently contains the build guide, not a completed XLSX workbook.