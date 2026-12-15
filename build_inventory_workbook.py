"""Build a stock-movement workbook from real UCI Online Retail transactions (not stock-on-hand)."""
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter

ROOT=Path(__file__).resolve().parent
SOURCE=ROOT/"data"/"Online Retail.xlsx"
OUT=ROOT/"Inventory_Stock_Movement_Analysis.xlsx"
if not SOURCE.exists(): raise FileNotFoundError("Run source download first: data/Online Retail.xlsx")
df=pd.read_excel(SOURCE,engine="openpyxl")
if len(df) != 541909:
    raise ValueError(f"Unexpected UCI source row count: {len(df):,}; expected 541,909.")
required={"InvoiceNo","StockCode","Description","Quantity","InvoiceDate","UnitPrice","Country"}
missing=required.difference(df.columns)
if missing:
    raise ValueError(f"Missing required UCI columns: {sorted(missing)}")
df["InvoiceDate"]=pd.to_datetime(df["InvoiceDate"],errors="coerce")
df["Quantity"]=pd.to_numeric(df["Quantity"],errors="coerce")
df["UnitPrice"]=pd.to_numeric(df["UnitPrice"],errors="coerce")
df["InvoiceNo"]=df["InvoiceNo"].astype(str)
df["IsCancellation"]=df["InvoiceNo"].str.startswith("C")
df["LineSales"]=df["Quantity"]*df["UnitPrice"]
valid=df[df["InvoiceDate"].notna() & ~df["IsCancellation"] & df["Quantity"].gt(0) & df["UnitPrice"].gt(0)].copy()
valid["Month"]=valid["InvoiceDate"].dt.to_period("M").astype(str)
products=valid.groupby(["StockCode","Description"],dropna=False).agg(Units_Sold=("Quantity","sum"),Orders=("InvoiceNo","nunique"),Sales_Value=("LineSales","sum"),First_Sale=("InvoiceDate","min"),Last_Sale=("InvoiceDate","max"),Active_Months=("Month","nunique")).reset_index()
products["Avg_Units_Per_Active_Month"]=products["Units_Sold"]/products["Active_Months"].clip(lower=1)
products=products.sort_values("Units_Sold",ascending=False)
monthly=valid.groupby("Month",as_index=False).agg(Units_Sold=("Quantity","sum"),Sales_Value=("LineSales","sum"),Orders=("InvoiceNo","nunique"))
country=valid.groupby("Country",as_index=False).agg(Units_Sold=("Quantity","sum"),Sales_Value=("LineSales","sum")).sort_values("Units_Sold",ascending=False)
wb=Workbook(); dash=wb.active; dash.title="Dashboard"; dash.sheet_view.showGridLines=False
navy="14243A"; teal="13B8A6"; white="FFFFFF"; gray="526273"
dash.merge_cells("A1:H1"); dash["A1"]="INVENTORY & STOCK MOVEMENT ANALYSIS"; dash["A1"].font=Font(size=18,bold=True,color=white); dash["A1"].fill=PatternFill("solid",fgColor=navy); dash.row_dimensions[1].height=34
dash.merge_cells("A2:H2"); dash["A2"]="Real UCI transaction history | Product movement and demand velocity — not on-hand inventory"; dash["A2"].font=Font(italic=True,color=gray)
kpis=[("Products Observed",int(valid["StockCode"].nunique())),("Units Sold",int(valid["Quantity"].sum())),("Orders",int(valid["InvoiceNo"].nunique())),("Sales Value (£)",float(valid["LineSales"].sum()))]
for i,(label,value) in enumerate(kpis):
    col=1+i*2; dash.merge_cells(start_row=4,start_column=col,end_row=4,end_column=col+1); dash.cell(4,col,label).font=Font(bold=True,color=white); dash.cell(4,col).fill=PatternFill("solid",fgColor=navy)
    dash.merge_cells(start_row=5,start_column=col,end_row=6,end_column=col+1); c=dash.cell(5,col,value); c.font=Font(size=16,bold=True,color=teal); c.alignment=Alignment(horizontal="center",vertical="center"); c.number_format='"£"#,##0.00' if i==3 else '#,##0'
def add_table(ws,title,frame):
    ws.sheet_view.showGridLines=False; ws.append([title]); ws["A1"].font=Font(size=15,bold=True,color=white); ws["A1"].fill=PatternFill("solid",fgColor=navy); ws.append(list(frame.columns))
    for c in ws[2]: c.font=Font(bold=True,color=white); c.fill=PatternFill("solid",fgColor=teal)
    for row in frame.itertuples(index=False,name=None):
        vals=[]
        for v in row:
            if pd.isna(v): vals.append(None)
            elif hasattr(v,"to_pydatetime"): vals.append(v.to_pydatetime())
            elif hasattr(v,"item"): vals.append(v.item())
            else: vals.append(v)
        ws.append(vals)
    ws.freeze_panes="A3"; ws.auto_filter.ref=ws.dimensions
    for col in ws.columns:
        letter=get_column_letter(col[0].column); ws.column_dimensions[letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,12),36)
add_table(wb.create_sheet("Product Movement"),"PRODUCT MOVEMENT SUMMARY",products)
add_table(wb.create_sheet("Monthly Trend"),"MONTHLY PRODUCT MOVEMENT",monthly)
add_table(wb.create_sheet("Country Demand"),"COUNTRY DEMAND MIX",country)
bc=BarChart(); bc.type="bar"; bc.title="Top 10 Products by Units Sold"; bc.height=8; bc.width=16
ws=wb["Product Movement"]; bc.add_data(Reference(ws,min_col=3,min_row=2,max_row=min(ws.max_row,12)),titles_from_data=True); bc.set_categories(Reference(ws,min_col=2,min_row=3,max_row=min(ws.max_row,12))); dash.add_chart(bc,"A8")
lc=LineChart(); lc.title="Monthly Units Sold"; lc.height=8; lc.width=16
ws=wb["Monthly Trend"]; lc.add_data(Reference(ws,min_col=2,min_row=2,max_row=ws.max_row),titles_from_data=True); lc.set_categories(Reference(ws,min_col=1,min_row=3,max_row=ws.max_row)); dash.add_chart(lc,"I8")
read=wb.create_sheet("Read Me")
notes=[
["SOURCE","UCI Machine Learning Repository — Online Retail"],
["DOI","10.24432/C5BW33"],
["LICENSE","CC BY 4.0; retain attribution"],
["URL","https://archive.ics.uci.edu/dataset/352/online+retail"],
["WHAT THIS MEASURES","Historical units sold, order frequency, sales value, active months and average units per active month."],
["NOT PROVIDED","The dataset has no stock-on-hand snapshot, supplier, lead time, reorder point or unit cost."],
["DO NOT CLAIM","Do not interpret this as current inventory, stock availability, inventory valuation or reorder recommendations."],
["CANCELLATIONS","Invoices beginning with C and non-positive quantity/price lines are excluded from movement KPIs."],
]
for r in notes: read.append(r)
read.column_dimensions["A"].width=24; read.column_dimensions["B"].width=115
for row in read.iter_rows():
    row[0].font=Font(bold=True,color=navy)
    if row[0].row==1:
        for c in row: c.font=Font(bold=True,color=white); c.fill=PatternFill("solid",fgColor=navy)
    row[1].alignment=Alignment(wrap_text=True)
# Consistent worksheet presentation and sensible column widths.
for sheet in wb.worksheets:
    sheet.freeze_panes = "A3" if sheet.title in {"Product Movement","Monthly Trend","Country Demand"} else "A2"
    for row in sheet.iter_rows():
        for cell in row:
            if cell.row == 1:
                cell.fill = PatternFill("solid", fgColor=navy)
                cell.font = Font(bold=True, color=white)
            elif cell.row == 2 and sheet.title in {"Product Movement","Monthly Trend","Country Demand"}:
                cell.fill = PatternFill("solid", fgColor=teal)
                cell.font = Font(bold=True, color=white)
    if sheet.title != "Dashboard" and sheet.title != "Read Me":
        sheet.auto_filter.ref = sheet.dimensions
    for col_cells in sheet.columns:
        letter = get_column_letter(col_cells[0].column)
        max_len = min(max(len(str(cell.value or "")) for cell in col_cells[:250]) + 2, 38)
        sheet.column_dimensions[letter].width = max(12, max_len)

wb.active = 0
wb.save(OUT)

# Re-open the produced file and validate workbook structure and chart objects.
check = __import__("openpyxl").load_workbook(OUT, read_only=False, data_only=False)
expected = {"Dashboard","Product Movement","Monthly Trend","Country Demand","Read Me"}
missing_sheets = expected.difference(check.sheetnames)
if missing_sheets:
    raise RuntimeError(f"Workbook missing sheets: {sorted(missing_sheets)}")
if len(check["Dashboard"]._charts) != 2:
    raise RuntimeError(f"Expected 2 dashboard charts; found {len(check['Dashboard']._charts)}.")
check.close()
print(f"VALIDATION PASS: {len(expected)} sheets; 2 embedded charts; source rows={len(df):,}.")
print(f"Created {OUT.name}; valid lines={len(valid):,}; products={valid['StockCode'].nunique():,}")
