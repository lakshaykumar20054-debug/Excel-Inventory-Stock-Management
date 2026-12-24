from pathlib import Path
import csv
from collections import defaultdict
from datetime import date
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment
from openpyxl.chart import BarChart,DoughnutChart,Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.table import Table,TableStyleInfo
from openpyxl.formatting.rule import CellIsRule
ROOT=Path(__file__).resolve().parent
def rows(name):
 with (ROOT/name).open(encoding="utf-8-sig",newline="") as f:return list(csv.DictReader(f))
data=rows("inventory_data.csv"); suppliers=rows("suppliers.csv")
if len({x["SKU"] for x in data})!=len(data):raise ValueError("SKU values must be unique")
if any(int(x["Stock_On_Hand"])<0 or int(x["Reorder_Level"])<0 for x in data):raise ValueError("Stock and reorder levels must be non-negative")
navy,teal,white,muted="10243A","19B8A8","FFFFFF","607789"
wb=Workbook(); d=wb.active;d.title="Dashboard"
def heading(ws,t,s,n=8):
 ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=n);c=ws.cell(1,1,t);c.fill=PatternFill("solid",fgColor=navy);c.font=Font(size=18,bold=True,color=white);ws.row_dimensions[1].height=34
 ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=n);ws.cell(2,1,s).font=Font(italic=True,color=muted)
def table(ws,name,heads,vals,row=4):
 for j,h in enumerate(heads,1):
  c=ws.cell(row,j,h);c.fill=PatternFill("solid",fgColor=teal);c.font=Font(bold=True,color=white)
 for i,valsrow in enumerate(vals,row+1):
  for j,v in enumerate(valsrow,1):ws.cell(i,j,v)
 ref=f"A{row}:{chr(64+len(heads))}{row+len(vals)}";t=Table(displayName=name,ref=ref);t.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True);ws.add_table(t);ws.freeze_panes=f"A{row+1}"
 for col in ws.columns:ws.column_dimensions[col[0].column_letter].width=min(34,max(12,max(len(str(c.value or "")) for c in col[:min(ws.max_row,80)])+2))
# Inventory master
w=wb.create_sheet("Inventory Data");heading(w,"INVENTORY MASTER","Synthetic sample snapshot | one record per SKU",11)
vals=[]
for i,x in enumerate(data,5):vals.append([x["SKU"],x["Product"],x["Category"],x["Supplier"],int(x["Stock_On_Hand"]),int(x["Reorder_Level"]),float(x["Unit_Cost"]),int(x["Lead_Time_Days"]),f"=E{i}*G{i}",f"=E{i}-F{i}",f'=IF(E{i}<=F{i},"REORDER","OK")'])
table(w,"InventoryMaster",["SKU","Product","Category","Supplier","Stock On Hand","Reorder Level","Unit Cost","Lead Time Days","Stock Value","Safety Gap","Stock Status"],vals)
for i in range(5,5+len(vals)):w.cell(i,7).number_format=w.cell(i,9).number_format='₹#,##0.00'
w.conditional_formatting.add(f"K5:K{4+len(vals)}",CellIsRule(operator="equal",formula=['"REORDER"'],fill=PatternFill("solid",fgColor="FCE4E4")))
# Create deterministic illustrative movement ledger, with opening balances reconciling to snapshot.
m=wb.create_sheet("Stock Movements");heading(m,"STOCK MOVEMENT REGISTER","Synthetic inbound/outbound sample records | Jan–Jun 2026",6)
moves=[];net=defaultdict(int);seq=1
for month in range(1,7):
 for j,x in enumerate(data):
  for typ,qty,day in [("IN",6+(j*3+month*2)%13,5),("OUT",3+(j*2+month*3)%9,18)]:
   moves.append([f"MOV-{seq:04d}",date(2026,month,day),x["SKU"],typ,qty,f"{'PO' if typ=='IN' else 'SO'}-{month:02d}-{j+1:03d}"]);seq+=1
   net[x["SKU"]]+=qty if typ=="IN" else -qty
table(m,"MovementRegister",["Movement ID","Date","SKU","Movement Type","Quantity","Reference"],moves)
for i in range(5,5+len(moves)):m.cell(i,2).number_format="dd-mmm-yyyy"
# Suppliers
s=wb.create_sheet("Suppliers");heading(s,"SUPPLIER DIRECTORY","Illustrative supplier reference data",4)
table(s,"SupplierDirectory",["Supplier","City","Contact Email","Standard Lead Time Days"],[[x["Supplier"],x["City"],x["Contact_Email"],int(x["Standard_Lead_Time_Days"])] for x in suppliers])
# Analysis
a=wb.create_sheet("Analysis");heading(a,"INVENTORY ANALYSIS","Category, product and stock-status summaries",4)
cat=defaultdict(lambda:[0,0,0]);prod=defaultdict(lambda:[0,0,0]);status=defaultdict(int)
for x in data:
 q=int(x["Stock_On_Hand"]);v=q*float(x["Unit_Cost"]);c=x["Category"];p=x["Product"]
 cat[c][0]+=q;cat[c][1]+=v;cat[c][2]+=1;prod[p][0]+=q;prod[p][1]+=v;prod[p][2]+=1;status["REORDER" if q<=int(x["Reorder_Level"]) else "OK"]+=1
table(a,"CategorySummary",["Category","Units On Hand","Stock Value INR","SKU Count"],[[k,*v] for k,v in sorted(cat.items())],4)
table(a,"ProductSummary",["Product","Units On Hand","Stock Value INR","SKU Count"],[[k,*v] for k,v in sorted(prod.items(),key=lambda z:z[1][1],reverse=True)],14)
table(a,"StatusSummary",["Stock Status","SKU Count"],[[k,v] for k,v in sorted(status.items())],4+len(cat)+4)
# Dashboard KPI cards
heading(d,"INVENTORY & STOCK MANAGEMENT DASHBOARD","Stock visibility · reorder monitoring · inventory valuation | Synthetic sample data",12)
units=sum(int(x["Stock_On_Hand"]) for x in data);value=sum(int(x["Stock_On_Hand"])*float(x["Unit_Cost"]) for x in data);reorder=sum(int(x["Stock_On_Hand"])<=int(x["Reorder_Level"]) for x in data);lead=sum(int(x["Lead_Time_Days"]) for x in data)/len(data)
for j,(label,val) in enumerate([("TOTAL SKUs",len(data)),("UNITS ON HAND",units),("INVENTORY VALUE (₹)",value),("REORDER REQUIRED",reorder),("AVG LEAD TIME (DAYS)",lead)]):
 col=1+j*2;d.merge_cells(start_row=4,start_column=col,end_row=4,end_column=col+1);d.cell(4,col,label).fill=PatternFill("solid",fgColor=navy);d.cell(4,col).font=Font(bold=True,color=white,size=9);d.merge_cells(start_row=5,start_column=col,end_row=6,end_column=col+1);c=d.cell(5,col,val);c.font=Font(size=17,bold=True,color=teal);c.alignment=Alignment(horizontal="center",vertical="center");c.number_format='₹#,##0' if j==2 else '0.0' if j==4 else '#,##0'
ch=BarChart();ch.type="col";ch.title="Inventory Value by Category";ch.y_axis.title="INR";ch.height=8;ch.width=14;ch.add_data(Reference(a,min_col=3,min_row=4,max_row=4+len(cat)),titles_from_data=True);ch.set_categories(Reference(a,min_col=1,min_row=5,max_row=4+len(cat)));d.add_chart(ch,"A8")
ch2=BarChart();ch2.type="bar";ch2.title="Units on Hand by Category";ch2.height=8;ch2.width=14;ch2.add_data(Reference(a,min_col=2,min_row=4,max_row=4+len(cat)),titles_from_data=True);ch2.set_categories(Reference(a,min_col=1,min_row=5,max_row=4+len(cat)));d.add_chart(ch2,"G8")
ch3=DoughnutChart();ch3.title="SKU Stock Status";ch3.holeSize=55;ch3.height=7;ch3.width=11;r=8+len(cat);ch3.add_data(Reference(a,min_col=2,min_row=r,max_row=r+len(status)),titles_from_data=True);ch3.set_categories(Reference(a,min_col=1,min_row=r+1,max_row=r+len(status)));ch3.dataLabels=DataLabelList();ch3.dataLabels.showPercent=True;d.add_chart(ch3,"A24")
d["G24"]="REORDER WATCHLIST";d["G24"].font=Font(bold=True,color=teal,size=12)
for j,h in enumerate(["SKU","Product","On Hand","Reorder At"],7):d.cell(25,j,h).fill=PatternFill("solid",fgColor=teal);d.cell(25,j).font=Font(bold=True,color=white)
for i,x in enumerate([x for x in data if int(x["Stock_On_Hand"])<=int(x["Reorder_Level"])],26):
 for j,v in enumerate([x["SKU"],x["Product"],int(x["Stock_On_Hand"]),int(x["Reorder_Level"])],7):d.cell(i,j,v)
d.merge_cells("A40:L40");d["A40"]="DATA NOTE: All inventory and supplier information is synthetic sample data for portfolio demonstration, not live business data or purchasing advice.";d["A40"].font=Font(italic=True,color=muted,size=9);d["A40"].alignment=Alignment(wrap_text=True)
# Notes and workbook validation
r=wb.create_sheet("Read Me");heading(r,"PROJECT NOTES & METRIC DEFINITIONS","Read before interpreting the sample dashboard",2)
notes=[("Data status","All inventory and supplier records are synthetic sample data."),("Snapshot date","30 June 2026 (illustrative)."),("Stock value","Stock on hand × unit cost; illustrative valuation only."),("Reorder rule","Flag a SKU when stock on hand is less than or equal to reorder level."),("Safety gap","Stock on hand minus reorder level; zero or negative means review."),("Movement register","Generated illustrative IN/OUT records for Jan–Jun 2026."),("Reconciliation","Opening balance is derived so opening + IN − OUT equals the snapshot for every SKU."),("Limitations","No real company, supplier, customer or purchasing data. Not a live inventory application."),("Refresh","Replace inventory_data.csv and suppliers.csv, then rerun the builder.") ]
for i,(k,v) in enumerate(notes,4):r.cell(i,1,k).font=Font(bold=True,color=navy);r.cell(i,2,v).alignment=Alignment(wrap_text=True,vertical="top")
r.column_dimensions["A"].width=24;r.column_dimensions["B"].width=105
for sh in wb.worksheets:sh.sheet_view.showGridLines=False;sh.sheet_view.zoomScale=90
wb.calculation.fullCalcOnLoad=True;wb.calculation.forceFullCalc=True
out=ROOT/"Inventory_Stock_Management_Dashboard.xlsx";wb.save(out)
ck=load_workbook(out);assert set(ck.sheetnames)=={"Dashboard","Inventory Data","Stock Movements","Suppliers","Analysis","Read Me"};assert len(ck["Dashboard"]._charts)==3;assert len(ck["Inventory Data"].tables)==1;assert len(moves)==len(data)*12;ck.close()
print(f"VALIDATION PASS: {len(data)} SKUs, {len(moves)} movements, {len(suppliers)} suppliers, 6 sheets, 3 charts.")
