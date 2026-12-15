from pathlib import Path
import csv
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import DataBarRule
from openpyxl.utils import get_column_letter

base=Path(__file__).resolve().parent
with (base/'sales_data.csv').open(newline='',encoding='utf-8') as f:
    data=list(csv.DictReader(f))
wb=Workbook()
s=wb.active
s.title='Sales Data'
s.append(['Order Date','Order ID','Region','State','Channel','Category','Product','Units','Unit Price','Unit Cost','Revenue','Total Cost','Profit','Profit Margin','Payment'])
for r,x in enumerate(data,2):
    vals=[datetime.strptime(x['Order_Date'],'%Y-%m-%d'),x['Order_ID'],x['Region'],x['State'],x['Sales_Channel'],x['Category'],x['Product'],int(x['Units_Sold']),float(x['Unit_Price']),float(x['Unit_Cost'])]
    for c,v in enumerate(vals,1): s.cell(r,c,v)
    s.cell(r,11,f'=H{r}*I{r}'); s.cell(r,12,f'=H{r}*J{r}'); s.cell(r,13,f'=K{r}-L{r}'); s.cell(r,14,f'=IFERROR(M{r}/K{r},0)'); s.cell(r,15,x['Payment_Mode'])
n=s.max_row
for c in s[1]: c.fill=PatternFill('solid',fgColor='14243A'); c.font=Font(color='FFFFFF',bold=True)
for i,w in enumerate([15,14,13,17,17,18,22,10,14,14,15,15,15,15,16],1): s.column_dimensions[get_column_letter(i)].width=w
for r in range(2,n+1):
    s.cell(r,1).number_format='dd-mmm-yyyy'
    for c in (9,10,11,12,13): s.cell(r,c).number_format='₹#,##0.00'
    s.cell(r,14).number_format='0.0%'
t=Table(displayName='SalesTable',ref='A1:O'+str(n)); t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True); s.add_table(t); s.freeze_panes='A2'
s.conditional_formatting.add('M2:M'+str(n),DataBarRule(start_type='min',end_type='max',color='12B8A6'))

a=wb.create_sheet('Analysis')
a.append(['Month','Revenue','Profit','Units Sold','','Region','Revenue','Profit','','Category','Revenue'])
for m in range(1,13):
    r=m+1
    a.cell(r,1,f'=TEXT(DATE(2025,{m},1),"mmm")')
    a.cell(r,2,'=SUMIFS(\'Sales Data\'!$K$2:$K$'+str(n)+',\'Sales Data\'!$A$2:$A$'+str(n)+',">="&DATE(2025,'+str(m)+',1),\'Sales Data\'!$A$2:$A$'+str(n)+',"<"&EDATE(DATE(2025,'+str(m)+',1),1))')
    a.cell(r,3,'=SUMIFS(\'Sales Data\'!$M$2:$M$'+str(n)+',\'Sales Data\'!$A$2:$A$'+str(n)+',">="&DATE(2025,'+str(m)+',1),\'Sales Data\'!$A$2:$A$'+str(n)+',"<"&EDATE(DATE(2025,'+str(m)+',1),1))')
    a.cell(r,4,'=SUMIFS(\'Sales Data\'!$H$2:$H$'+str(n)+',\'Sales Data\'!$A$2:$A$'+str(n)+',">="&DATE(2025,'+str(m)+',1),\'Sales Data\'!$A$2:$A$'+str(n)+',"<"&EDATE(DATE(2025,'+str(m)+',1),1))')
for r,name in enumerate(['North','South','East','West'],2):
    a.cell(r,6,name); a.cell(r,7,'=SUMIF(\'Sales Data\'!$C$2:$C$'+str(n)+',F'+str(r)+',\'Sales Data\'!$K$2:$K$'+str(n)+')'); a.cell(r,8,'=SUMIF(\'Sales Data\'!$C$2:$C$'+str(n)+',F'+str(r)+',\'Sales Data\'!$M$2:$M$'+str(n)+')')
for r,name in enumerate(['Electronics','Furniture','Office Supplies','Accessories'],2):
    a.cell(r,10,name); a.cell(r,11,'=SUMIF(\'Sales Data\'!$F$2:$F$'+str(n)+',J'+str(r)+',\'Sales Data\'!$K$2:$K$'+str(n)+')')
for c in a[1]: c.fill=PatternFill('solid',fgColor='14243A'); c.font=Font(color='FFFFFF',bold=True)
for col in range(1,12): a.column_dimensions[get_column_letter(col)].width=20

d=wb.create_sheet('Dashboard',0); d.sheet_view.showGridLines=False
d.merge_cells('A1:L2'); d['A1']='SALES PERFORMANCE DASHBOARD'; d['A1'].font=Font(size=22,bold=True,color='FFFFFF'); d['A1'].fill=PatternFill('solid',fgColor='14243A'); d['A1'].alignment=Alignment(horizontal='center')
k=[('TOTAL REVENUE','=SUM(\'Sales Data\'!K2:K'+str(n)+')','₹#,##0'),('TOTAL PROFIT','=SUM(\'Sales Data\'!M2:M'+str(n)+')','₹#,##0'),('ORDERS','=COUNTA(\'Sales Data\'!B2:B'+str(n)+')','#,##0'),('UNITS SOLD','=SUM(\'Sales Data\'!H2:H'+str(n)+')','#,##0'),('PROFIT MARGIN','=IFERROR(SUM(\'Sales Data\'!M2:M'+str(n)+')/SUM(\'Sales Data\'!K2:K'+str(n)+'),0)','0.0%')]
for (label,formula,fmt),col in zip(k,[1,3,5,7,9]):
    d.merge_cells(start_row=4,start_column=col,end_row=4,end_column=col+1); d.merge_cells(start_row=5,start_column=col,end_row=6,end_column=col+1)
    q=d.cell(4,col,label); q.fill=PatternFill('solid',fgColor='12B8A6'); q.font=Font(color='FFFFFF',bold=True); q.alignment=Alignment(horizontal='center')
    v=d.cell(5,col,formula); v.fill=PatternFill('solid',fgColor='EAF3F5'); v.font=Font(color='14243A',bold=True,size=16); v.alignment=Alignment(horizontal='center'); v.number_format=fmt
for col in range(1,13): d.column_dimensions[get_column_letter(col)].width=14
lc=LineChart(); lc.title='Monthly Revenue & Profit'; lc.style=13; lc.legend.position='b'; lc.add_data(Reference(a,min_col=2,max_col=3,min_row=1,max_row=13),titles_from_data=True); lc.set_categories(Reference(a,min_col=1,min_row=2,max_row=13)); lc.height=8.5; lc.width=15; d.add_chart(lc,'A9')
bc=BarChart(); bc.type='bar'; bc.title='Revenue by Region'; bc.style=13; bc.legend.position='b'; bc.add_data(Reference(a,min_col=7,min_row=1,max_row=5),titles_from_data=True); bc.set_categories(Reference(a,min_col=6,min_row=2,max_row=5)); bc.height=8.5; bc.width=13; d.add_chart(bc,'G9')
cc=BarChart(); cc.title='Revenue by Category'; cc.style=13; cc.legend.position='b'; cc.add_data(Reference(a,min_col=11,min_row=1,max_row=5),titles_from_data=True); cc.set_categories(Reference(a,min_col=10,min_row=2,max_row=5)); cc.height=8.5; cc.width=15; d.add_chart(cc,'A25')
d.merge_cells('G25:L25'); d['G25']='PROJECT NOTES'; d['G25'].font=Font(bold=True,color='FFFFFF',size=12); d['G25'].fill=PatternFill('solid',fgColor='12B8A6'); d['G25'].alignment=Alignment(horizontal='center')
d.merge_cells('G26:L31'); d['G26']='Sample dataset: 144 fictional sales orders from 2025.\\n\\nExplore the Sales Data sheet using filters.\\n\\nAnalysis covers monthly trends, regional performance and product categories.\\n\\nAll values are calculated from the included sample data.'; d['G26'].font=Font(color='14243A',size=11); d['G26'].fill=PatternFill('solid',fgColor='EAF3F5'); d['G26'].alignment=Alignment(wrap_text=True,vertical='top',horizontal='left'); d['G26'].border=__import__('openpyxl').styles.Border(left=__import__('openpyxl').styles.Side(style='thin',color='D5E3E8'),right=__import__('openpyxl').styles.Side(style='thin',color='D5E3E8'),top=__import__('openpyxl').styles.Side(style='thin',color='D5E3E8'),bottom=__import__('openpyxl').styles.Side(style='thin',color='D5E3E8'))
for rr in range(26,32): d.row_dimensions[rr].height=24
d.freeze_panes='A4'
try: wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode='auto'
except Exception: pass
out=base/'Sales_Performance_Analysis_Dashboard.xlsx'; wb.save(out)
print('Created',out,'with',len(data),'records')
