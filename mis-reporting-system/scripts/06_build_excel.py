"""Builds the Excel MIS workbook. All report numbers are live Excel formulas."""
import csv, sys, datetime as dt
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule, ColorScaleRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.pivot import PivotSource
from openpyxl.pivot.table import TableDefinition, Location, PivotField, FieldItem, RowColField, RowColItem, DataField, PivotTableStyle
from openpyxl.pivot.cache import CacheDefinition, CacheField, CacheSource, WorksheetSource, SharedItems
from openpyxl.pivot.fields import Text, Index

ROOT=Path(__file__).resolve().parents[1]; D=ROOT/'01_Data'
OUT=Path(sys.argv[1]) if len(sys.argv)>1 else ROOT/'02_Excel'/'NovaTech_MIS_Workbook.xlsx'
rd=lambda f,n:list(csv.DictReader(open(D/f/f'{n}.csv',encoding='utf-8')))
day=lambda s:dt.datetime.strptime(s,'%Y-%m-%d')
emps=rd('Cleaned','employees');prods=rd('Cleaned','products');depts=rd('Cleaned','departments');regs=rd('Cleaned','regions')
sales=rd('Cleaned','sales');targets=rd('Cleaned','targets');exps=rd('Cleaned','expenses');raw=rd('Original','sales_raw');log=rd('Cleaned','cleaning_log')
sales_emps=[e for e in emps if e['department_id'] in('D01','D02','D03','D04')]
MONTHS=[dt.datetime(2025,m,1) for m in range(4,13)]+[dt.datetime(2026,m,1) for m in range(1,4)]
N=len(sales); LAST=N+1

NAVY='1F3864'; F='Arial'
def font(**k): return Font(name=F,size=k.pop('size',10),**k)
fill=lambda c:PatternFill('solid',fgColor=c,bgColor=c)
thin=Side(style='thin',color='BFBFBF'); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
INR='₹#,##0;[Red]-₹#,##0'; PCT='0.0%;[Red]-0.0%'; DATE='dd-mmm-yyyy'; MON='mmm-yyyy'; NUM='#,##0'
GREEN,AMBER,RED='C6EFCE','FFEB9C','FFC7CE'

wb=Workbook(); wb.remove(wb.active)
def sheet(name,color=NAVY):
    ws=wb.create_sheet(name); ws.sheet_properties.tabColor=color; ws.sheet_view.showGridLines=False; return ws
def cell(ws,r,c,v,fmt=None,bold=False,border=True,fc='000000',bg=None):
    x=ws.cell(r,c,v); x.font=font(bold=bold,color=fc)
    if fmt: x.number_format=fmt
    if border: x.border=BOX
    if bg: x.fill=fill(bg)
    return x
def header(ws,r,c,labels,bg=NAVY):
    for i,h in enumerate(labels):
        x=cell(ws,r,c+i,h,bold=True,fc='FFFFFF',bg=bg); x.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
def title(ws,text,sub):
    ws['A1']=text; ws['A1'].font=font(size=16,bold=True,color=NAVY)
    ws['A2']=sub; ws['A2'].font=font(italic=True,color='595959')
def section(ws,r,text,c=1):
    x=ws.cell(r,c,text); x.font=font(size=12,bold=True,color=NAVY)
def widths(ws,*w):
    for i,v in enumerate(w,1): ws.column_dimensions[L(i)].width=v
def name(n,ref): wb.defined_names[n]=DefinedName(n,attr_text=ref)
def status_cf(ws,rng,rules):
    first=rng.split(':')[0]
    for text,color in rules:
        ws.conditional_formatting.add(rng,FormulaRule(formula=[f'{first}="{text}"'],fill=fill(color),stopIfTrue=True))
def style_chart(ch,title_,w=18,h=7.5,legend=True):
    ch.title=title_; ch.width=w; ch.height=h; ch.roundedCorners=False; ch.title.overlay=False
    ch.x_axis.delete=False; ch.y_axis.delete=False
    if legend: ch.legend.position='b'; ch.legend.overlay=False
    else: ch.legend=None
def bar(ws_data,cats,cols,hrow,r1,r2,title_,horizontal=False,legend=False,**k):
    ch=BarChart(); ch.type='bar' if horizontal else 'col'
    for c in cols: ch.add_data(Reference(ws_data,min_col=c,min_row=hrow,max_row=r2),titles_from_data=True)
    ch.set_categories(Reference(ws_data,min_col=cats,min_row=r1,max_row=r2))
    style_chart(ch,title_,legend=legend,**k); ch.y_axis.number_format='#,##0'; ch.y_axis.majorGridlines=ch.y_axis.majorGridlines
    if horizontal: ch.x_axis.scaling.orientation='maxMin'
    return ch

# ---------- create sheets in the required order ----------
S={n:sheet(n,c) for n,c in [('Raw_Data','7F7F7F'),('Cleaned_Data','7F7F7F'),('Daily_Sales','2E75B6'),('Monthly_Sales','2E75B6'),
 ('Employee_Performance','2E75B6'),('Target_vs_Achievement','2E75B6'),('Profit_and_Loss','2E75B6'),('Management_Summary','C00000'),
 ('Weekly_Sales','2E75B6'),('Pivot_Analysis','548235'),('Cleaning_Log','7F7F7F'),('Employees','BF8F00'),('Products','BF8F00'),
 ('Departments','BF8F00'),('Regions','BF8F00'),('Targets','BF8F00'),('Expenses','BF8F00'),('How_To_Use','548235')]}

def table(ws,rows,cols,fmts={},extra=()):
    h=cols+[e[0] for e in extra]; header(ws,1,1,h)
    for i,r in enumerate(rows,2):
        for j,k in enumerate(cols,1):
            v=r[k]
            if k in('joining_date','month_start','expense_date'): v=day(v)
            elif v.lstrip('-').isdigit(): v=int(v)
            cell(ws,i,j,v,fmts.get(k))
        for j,(_,f,fm) in enumerate(extra,len(cols)+1): cell(ws,i,j,f(i),fm)
    for j,k in enumerate(h,1): ws.column_dimensions[L(j)].width=max(16,len(k)+4)
    ws.freeze_panes='B2'; ws.auto_filter.ref=f'A1:{L(len(h))}{len(rows)+1}'

table(S['Employees'],emps,list(emps[0]),{'joining_date':DATE,'monthly_salary':INR})
table(S['Products'],prods,list(prods[0]),{'unit_price':INR,'unit_cost':INR}); S['Products'].column_dimensions['B'].width=32
table(S['Departments'],depts,list(depts[0])); table(S['Regions'],regs,list(regs[0]))
TL=len(targets)+1
table(S['Targets'],targets,list(targets[0]),{'month_start':MON,'target_amount':INR},extra=[
 ('department_id',lambda i:f'=VLOOKUP(C{i},Employees!$A$2:$D$31,4,FALSE)',None),
 ('actual_sales',lambda i:f'=SUMIFS(s_Revenue,s_Emp,C{i},s_Month,B{i})',INR),
 ('achievement_pct',lambda i:f'=IFERROR(F{i}/D{i},0)',PCT),
 ('target_gap',lambda i:f'=F{i}-D{i}',INR),
 ('status',lambda i:f'=IF(G{i}>=1,"Achieved",IF(G{i}>=0.9,"Near Target","Below Target"))',None)])
status_cf(S['Targets'],f'I2:I{TL}',[('Achieved',GREEN),('Near Target',AMBER),('Below Target',RED)])
XL=len(exps)+1
table(S['Expenses'],exps,list(exps[0]),{'expense_date':DATE,'amount':INR},extra=[('month',lambda i:f'=DATE(YEAR(B{i}),MONTH(B{i}),1)',MON)])
S['Expenses'].column_dimensions['D'].width=26; S['Expenses'].column_dimensions['E'].width=36
for n,sh,col,last in [('t_Month','Targets','B',TL),('t_Emp','Targets','C',TL),('t_Target','Targets','D',TL),('t_Dept','Targets','E',TL),
  ('x_Dept','Expenses','C',XL),('x_Category','Expenses','D',XL),('x_Amount','Expenses','F',XL),('x_Month','Expenses','H',XL)]:
    name(n,f'{sh}!${col}$2:${col}${last}')

# ---------- Raw data (untouched) + audit check columns ----------
ws=S['Raw_Data']; cols=list(raw[0]); header(ws,1,1,cols); header(ws,1,12,['Is_Duplicate','Missing_Fields','Audit_Status'],'833C0B')
for i,r in enumerate(raw,2):
    for j,k in enumerate(cols,1):
        v=r[k]
        if k=='transaction_date':
            try: v=day(v)
            except ValueError: pass
        elif k in('quantity','unit_price','discount_pct') and v!='': v=int(v)
        x=ws.cell(i,j,None if v=='' else v); x.font=font()
        if isinstance(v,dt.datetime): x.number_format=DATE
    ws.cell(i,12,f'=IF(COUNTIF($A$2:A{i},A{i})>1,"Duplicate","")').font=font()
    ws.cell(i,13,f'=COUNTBLANK(E{i})+COUNTBLANK(G{i})+COUNTBLANK(H{i})+COUNTBLANK(I{i})+COUNTBLANK(J{i})').font=font()
    ws.cell(i,14,f'=IF(L{i}="Duplicate","Remove: duplicate",IF(G{i}="","Reject: no quantity",IF(G{i}<=0,"Reject: bad quantity",'
      f'IF(ISNA(MATCH(TRIM(C{i}),Employees!$A$2:$A$31,0)),"Reject: unknown employee",'
      f'IF(AND(ISNUMBER(B{i}),OR(B{i}<DATE(2025,4,1),B{i}>DATE(2026,3,31))),"Reject: date outside FY",'
      f'IF(M{i}>0,"Fix: missing value",IF(OR(ISTEXT(B{i}),NOT(EXACT(C{i},UPPER(TRIM(C{i})))),NOT(EXACT(F{i},TRIM(F{i})))),"Fix: format","OK")))))))').font=font()
RL=len(raw)+1
widths(ws,16,18,13,12,11,16,10,11,13,17,3,14,15,28)
ws.freeze_panes='B2'; ws.auto_filter.ref=f'A1:N{RL}'
ws.conditional_formatting.add(f'N2:N{RL}',FormulaRule(formula=['LEFT($N2,6)="Reject"'],fill=fill(RED)))
ws.conditional_formatting.add(f'N2:N{RL}',FormulaRule(formula=['LEFT($N2,6)="Remove"'],fill=fill(RED)))
ws.conditional_formatting.add(f'N2:N{RL}',FormulaRule(formula=['LEFT($N2,3)="Fix"'],fill=fill(AMBER)))

# ---------- Cleaned data ----------
ws=S['Cleaned_Data']
H=['Transaction_ID','Date','Employee_ID','Product_ID','Region_ID','Customer_Type','Quantity','Unit_Price','Discount_Pct','Payment_Mode',
   'Employee_Name','Department_ID','Department','Product_Name','Category','Region','Unit_Cost','Revenue','COGS','Gross_Profit','Month','Week_Start','Day','First_Sale_Of_Day']
header(ws,1,1,H)
keys=list(raw[0])
for i,r in enumerate(sales,2):
    vals=[r[k] for k in keys]; vals[1]=day(vals[1])
    for j in (6,7,8): vals[j]=int(vals[j])
    f=[f'=_xlfn.XLOOKUP(C{i},Employees!$A$2:$A$31,Employees!$B$2:$B$31,"Not found")',
       f'=VLOOKUP(C{i},Employees!$A$2:$D$31,4,FALSE)',
       f'=INDEX(Departments!$B$2:$B$9,MATCH(L{i},Departments!$A$2:$A$9,0))',
       f'=VLOOKUP(D{i},Products!$A$2:$E$13,2,FALSE)',
       f'=VLOOKUP(D{i},Products!$A$2:$E$13,3,FALSE)',
       f'=_xlfn.XLOOKUP(E{i},Regions!$A$2:$A$6,Regions!$B$2:$B$6,"Not found")',
       f'=IFERROR(VLOOKUP(D{i},Products!$A$2:$E$13,5,FALSE),0)',
       f'=G{i}*H{i}*(100-I{i})/100', f'=G{i}*Q{i}', f'=R{i}-S{i}',
       f'=DATE(YEAR(B{i}),MONTH(B{i}),1)', f'=B{i}-WEEKDAY(B{i},2)+1', f'=TEXT(B{i},"dddd")',
       f'=IF(COUNTIFS($C$2:C{i},C{i},$B$2:B{i},B{i})=1,1,0)']
    for j,v in enumerate(vals+f,1):
        x=ws.cell(i,j,v); x.font=font()
        fm={2:DATE,8:INR,17:INR,18:INR,19:INR,20:INR,21:MON,22:DATE}.get(j)
        if fm: x.number_format=fm
widths(ws,15,13,12,11,10,15,9,11,12,16,19,13,17,28,13,9,11,13,13,13,11,13,11,11)
ws.freeze_panes='B2'; ws.auto_filter.ref=f'A1:X{LAST}'
for rng,dv in [(f'C2:C{LAST}',DataValidation(type='list',formula1='=Employees!$A$2:$A$31')),
  (f'D2:D{LAST}',DataValidation(type='list',formula1='=Products!$A$2:$A$13')),
  (f'G2:G{LAST}',DataValidation(type='whole',operator='greaterThan',formula1='0')),
  (f'I2:I{LAST}',DataValidation(type='whole',operator='between',formula1='0',formula2='100')),
  (f'B2:B{LAST}',DataValidation(type='date',operator='between',formula1='DATE(2025,4,1)',formula2='DATE(2026,3,31)'))]:
    dv.showErrorMessage=True; dv.error='Value not allowed for this column'; dv.add(rng); ws.add_data_validation(dv)
for n,col in [('s_Date','B'),('s_Emp','C'),('s_Prod','D'),('s_Reg','E'),('s_Qty','G'),('s_Dept','L'),('s_Revenue','R'),('s_COGS','S'),('s_GP','T'),('s_Month','U'),('s_Week','V'),('s_FirstDay','X')]:
    name(n,f'Cleaned_Data!${col}$2:${col}${LAST}')

# ---------- Daily and weekly ----------
ws=S['Daily_Sales']; title(ws,'Daily Sales Report','Pick a date in the yellow cell. The full day-by-day table is below (Monday to Saturday).')
days=[]; d=MONTHS[0]
while d<=dt.datetime(2026,3,31):
    if d.weekday()<6: days.append(d)
    d+=dt.timedelta(1)
first=10; end=first+len(days)-1
cell(ws,4,1,'Select date',bold=True); cell(ws,4,2,dt.datetime(2026,3,31),DATE,bg='FFFF00')
dv=DataValidation(type='list',formula1=f'=$A${first}:$A${end}'); dv.add('B4'); ws.add_data_validation(dv)
header(ws,5,1,['Day','Transactions','Quantity Sold','Total Revenue','Gross Profit'])
for c,(f,fm) in enumerate([('=TEXT(B4,"dddd")',None),('=COUNTIFS(s_Date,B4)',NUM),('=SUMIFS(s_Qty,s_Date,B4)',NUM),('=SUMIFS(s_Revenue,s_Date,B4)',INR),('=SUMIFS(s_GP,s_Date,B4)',INR)],1):
    cell(ws,6,c,f,fm,bold=True,bg='DDEBF7')
header(ws,9,1,['Date','Day','Transactions','Quantity Sold','Total Revenue','Average Sale','Gross Profit'])
for i,d in enumerate(days,first):
    for c,(f,fm) in enumerate([(d,DATE),(f'=TEXT(A{i},"ddd")',None),(f'=COUNTIFS(s_Date,A{i})',NUM),(f'=SUMIFS(s_Qty,s_Date,A{i})',NUM),
        (f'=SUMIFS(s_Revenue,s_Date,A{i})',INR),(f'=IFERROR(E{i}/C{i},0)',INR),(f'=SUMIFS(s_GP,s_Date,A{i})',INR)],1): cell(ws,i,c,f,fm)
r=end+1; cell(ws,r,1,'TOTAL',bold=True); cell(ws,r,2,'',bold=True)
for c,col in [(3,'C'),(4,'D'),(5,'E'),(7,'G')]: cell(ws,r,c,f'=SUM({col}{first}:{col}{end})',INR if c in(5,7) else NUM,bold=True)
cell(ws,r,6,f'=IFERROR(E{r}/C{r},0)',INR,bold=True)
ws.conditional_formatting.add(f'E{first}:E{end}',DataBarRule(start_type='num',start_value=0,end_type='max',color='5B9BD5'))
widths(ws,16,14,16,16,16,15,15); ws.freeze_panes=f'A{first}'

ws=S['Weekly_Sales']; title(ws,'Weekly Sales Report','Weeks run Monday to Sunday. The first and last weeks are part weeks.')
header(ws,4,1,['Week Start','Week End','Transactions','Quantity Sold','Total Revenue','Change vs Previous Week'])
w=dt.datetime(2025,3,31); i=5
while w<=dt.datetime(2026,3,30):
    for c,(f,fm) in enumerate([(w,DATE),(f'=A{i}+6',DATE),(f'=COUNTIFS(s_Week,A{i})',NUM),(f'=SUMIFS(s_Qty,s_Week,A{i})',NUM),
       (f'=SUMIFS(s_Revenue,s_Week,A{i})',INR),(f'=IFERROR((E{i}-E{i-1})/E{i-1},"N/A")',PCT)],1): cell(ws,i,c,f,fm)
    w+=dt.timedelta(7); i+=1
ws.conditional_formatting.add(f'E5:E{i-1}',DataBarRule(start_type='num',start_value=0,end_type='max',color='5B9BD5'))
widths(ws,15,15,15,15,17,24); ws.freeze_panes='A5'

# ---------- Monthly sales ----------
ws=S['Monthly_Sales']; title(ws,'Monthly Sales Report','FY 2025-26 (April 2025 to March 2026)')
header(ws,4,1,['Month','Transactions','Quantity Sold','Revenue','Growth vs Previous Month','COGS','Gross Profit','Gross Margin %'])
for i,m in enumerate(MONTHS,5):
    for c,(f,fm) in enumerate([(m,MON),(f'=COUNTIFS(s_Month,A{i})',NUM),(f'=SUMIFS(s_Qty,s_Month,A{i})',NUM),(f'=SUMIFS(s_Revenue,s_Month,A{i})',INR),
      (f'=IFERROR((D{i}-D{i-1})/D{i-1},"N/A")',PCT),(f'=SUMIFS(s_COGS,s_Month,A{i})',INR),(f'=D{i}-F{i}',INR),(f'=IFERROR(G{i}/D{i},0)',PCT)],1): cell(ws,i,c,f,fm)
cell(ws,17,1,'FY TOTAL',bold=True)
for c in (2,3,4,6,7): cell(ws,17,c,f'=SUM({L(c)}5:{L(c)}16)',NUM if c<4 else INR,bold=True)
cell(ws,17,5,'',bold=True); cell(ws,17,8,'=IFERROR(G17/D17,0)',PCT,bold=True)
ws.conditional_formatting.add('D5:D16',DataBarRule(start_type='num',start_value=0,end_type='max',color='5B9BD5'))
def matrix(top,label,keys_,names,crit,sheetname):
    header(ws,top,1,['ID',label]+[None]*12+['FY Total','Share %'])
    for j,m in enumerate(MONTHS,3): x=ws.cell(top,j,m); x.number_format=MON
    last=top+len(keys_)
    for i,k in enumerate(keys_,top+1):
        cell(ws,i,1,k); cell(ws,i,2,f'=INDEX({sheetname}!$B$2:$B${len(keys_)+1},MATCH(A{i},{sheetname}!$A$2:$A${len(keys_)+1},0))')
        for j in range(3,15): cell(ws,i,j,f'=SUMIFS(s_Revenue,{crit},$A{i},s_Month,{L(j)}${top})',INR)
        cell(ws,i,15,f'=SUM(C{i}:N{i})',INR,bold=True); cell(ws,i,16,f'=IFERROR(O{i}/SUM($O${top+1}:$O${last}),0)',PCT)
    cell(ws,last+1,1,''); cell(ws,last+1,2,'TOTAL',bold=True)
    for j in range(3,17): cell(ws,last+1,j,f'=SUM({L(j)}{top+1}:{L(j)}{last})',PCT if j==16 else INR,bold=True)
    ws.conditional_formatting.add(f'C{top+1}:N{last}',ColorScaleRule(start_type='min',start_color='FFFFFF',end_type='max',end_color='63BE7B'))
section(ws,19,'Product-wise revenue'); matrix(20,'Product',[p['product_id'] for p in prods],None,'s_Prod','Products')
section(ws,35,'Region-wise revenue'); matrix(36,'Region',[r['region_id'] for r in regs],None,'s_Reg','Regions')
ws.add_chart(bar(ws,1,[4],4,5,16,'Monthly Revenue (₹)'),'A45')
ws.add_chart(bar(ws,2,[15],20,21,32,'Revenue by Product (₹)',horizontal=True,h=9),'A62')
ws.add_chart(bar(ws,2,[15],36,37,41,'Revenue by Region (₹)'),'A82')
widths(ws,12,30,*[13]*12,15,10); ws.column_dimensions['D'].width=16; ws.column_dimensions['E'].width=16

# ---------- Employee performance ----------
ws=S['Employee_Performance']; title(ws,'Employee Performance Report','Category: 110%+ Top Performer; 95%+ On Target; 80%+ Needs Improvement; below 80% Underperformer')
header(ws,4,1,['Employee ID','Name','Department','Region','Transactions','Quantity','Revenue','Annual Target','Achievement %','Gross Profit','Selling Days','Revenue per Selling Day','Average Sale','Revenue / Annual Salary (x)','Rank by Achievement','Category'])
n1,n2=5,4+len(sales_emps)
for i,e in enumerate(sales_emps,n1):
    for c,(f,fm) in enumerate([(e['employee_id'],None),(f'=INDEX(Employees!$B$2:$B$31,MATCH(A{i},Employees!$A$2:$A$31,0))',None),
     (f'=INDEX(Departments!$B$2:$B$9,MATCH(VLOOKUP(A{i},Employees!$A$2:$D$31,4,FALSE),Departments!$A$2:$A$9,0))',None),
     (f'=INDEX(Regions!$B$2:$B$6,MATCH(INDEX(Employees!$F$2:$F$31,MATCH(A{i},Employees!$A$2:$A$31,0)),Regions!$A$2:$A$6,0))',None),
     (f'=COUNTIFS(s_Emp,A{i})',NUM),(f'=SUMIFS(s_Qty,s_Emp,A{i})',NUM),(f'=SUMIFS(s_Revenue,s_Emp,A{i})',INR),(f'=SUMIFS(t_Target,t_Emp,A{i})',INR),
     (f'=IFERROR(G{i}/H{i},0)',PCT),(f'=SUMIFS(s_GP,s_Emp,A{i})',INR),(f'=SUMIFS(s_FirstDay,s_Emp,A{i})',NUM),(f'=IFERROR(G{i}/K{i},0)',INR),(f'=IFERROR(G{i}/E{i},0)',INR),
     (f'=IFERROR(G{i}/(INDEX(Employees!$H$2:$H$31,MATCH(A{i},Employees!$A$2:$A$31,0))*12),0)','0.0"x"'),
     (f'=RANK(I{i},$I${n1}:$I${n2})',NUM),(f'=IF(I{i}>=1.1,"Top Performer",IF(I{i}>=0.95,"On Target",IF(I{i}>=0.8,"Needs Improvement","Underperformer")))',None)],1):
        cell(ws,i,c,f,fm)
status_cf(ws,f'P{n1}:P{n2}',[('Top Performer',GREEN),('On Target','DDEBF7'),('Needs Improvement',AMBER),('Underperformer',RED)])
ws.conditional_formatting.add(f'G{n1}:G{n2}',DataBarRule(start_type='num',start_value=0,end_type='max',color='5B9BD5'))
dr=n2+3; section(ws,dr-1,'Department performance')
header(ws,dr,1,['Dept ID','Department','Headcount','Transactions','Revenue','Annual Target','Achievement %','Target Gap','Status','Operating Expenses'])
for i,d in enumerate(depts,dr+1):
    for c,(f,fm) in enumerate([(d['department_id'],None),(f'=INDEX(Departments!$B$2:$B$9,MATCH(A{i},Departments!$A$2:$A$9,0))',None),
      (f'=COUNTIFS(Employees!$D$2:$D$31,A{i})',NUM),(f'=COUNTIFS(s_Dept,A{i})',NUM),(f'=SUMIFS(s_Revenue,s_Dept,A{i})',INR),(f'=SUMIFS(t_Target,t_Dept,A{i})',INR),
      (f'=IFERROR(E{i}/F{i},"N/A")',PCT),(f'=IF(F{i}=0,"N/A",E{i}-F{i})',INR),(f'=IF(F{i}=0,"No sales target",IF(E{i}>=F{i},"Achieved","Missed"))',None),(f'=SUMIFS(x_Amount,x_Dept,A{i})',INR)],1):
        cell(ws,i,c,f,fm)
status_cf(ws,f'I{dr+1}:I{dr+8}',[('Achieved',GREEN),('Missed',RED)])
tr=dr+11; section(ws,tr-1,'Top 5 and bottom 5 by achievement')
header(ws,tr,1,['Position','Top Performer','Achievement %','Revenue']); header(ws,tr,6,['Position','Low Performer','Achievement %','Revenue'],'833C0B')
rng=f'$I${n1}:$I${n2}'; nm=f'$B${n1}:$B${n2}'; rv=f'$G${n1}:$G${n2}'
for k in range(1,6):
    i=tr+k
    for c0,fn,col in [(1,'LARGE','C'),(6,'SMALL','H')]:
        cell(ws,i,c0,k); cell(ws,i,c0+1,f'=INDEX({nm},MATCH({col}{i},{rng},0))'); cell(ws,i,c0+2,f'={fn}({rng},{k})',PCT); cell(ws,i,c0+3,f'=INDEX({rv},MATCH({col}{i},{rng},0))',INR)
ch=bar(ws,2,[9],4,n1,n2,'Target achievement by salesperson',horizontal=True,h=12); ch.y_axis.number_format='0%'; ws.add_chart(ch,f'A{tr+8}')
widths(ws,13,20,18,18,15,13,15,15,15,17,12,16,13,16,12,19); ws.freeze_panes='C5'

# ---------- Target vs achievement ----------
ws=S['Target_vs_Achievement']; title(ws,'Target vs Achievement','Status: 100%+ Achieved; 90%+ Near Target; below 90% Below Target')
header(ws,4,1,['Month','Monthly Target','Actual Sales','Achievement %','Target Gap','Status'])
for i,m in enumerate(MONTHS,5):
    for c,(f,fm) in enumerate([(m,MON),(f'=SUMIFS(t_Target,t_Month,A{i})',INR),(f'=SUMIFS(s_Revenue,s_Month,A{i})',INR),(f'=IFERROR(C{i}/B{i},0)',PCT),(f'=C{i}-B{i}',INR),
      (f'=IF(D{i}>=1,"Achieved",IF(D{i}>=0.9,"Near Target","Below Target"))',None)],1): cell(ws,i,c,f,fm)
for c,f,fm in [(1,'FY TOTAL',None),(2,'=SUM(B5:B16)',INR),(3,'=SUM(C5:C16)',INR),(4,'=IFERROR(C17/B17,0)',PCT),(5,'=C17-B17',INR),(6,'=IF(D17>=1,"Achieved",IF(D17>=0.9,"Near Target","Below Target"))',None)]: cell(ws,17,c,f,fm,bold=True)
rules=[('Achieved',GREEN),('Near Target',AMBER),('Below Target',RED)]; status_cf(ws,'F5:F17',rules)
def ach_cf(rng):
    a=rng.split(':')[0]
    for f,c in [(f'{a}>=1',GREEN),(f'{a}>=0.9',AMBER),(f'{a}<0.9',RED)]: ws.conditional_formatting.add(rng,FormulaRule(formula=[f],fill=fill(c),stopIfTrue=True))
def heat(top,label,ids,namef,formula):
    header(ws,top,1,['ID',label]+[None]*12)
    for j,m in enumerate(MONTHS,3): x=ws.cell(top,j,m); x.number_format=MON
    for i,k in enumerate(ids,top+1):
        cell(ws,i,1,k); cell(ws,i,2,namef(i))
        for j in range(3,15): cell(ws,i,j,formula(i,L(j),top),PCT)
    ach_cf(f'C{top+1}:N{top+len(ids)}')
section(ws,19,'Department achievement % by month')
heat(20,'Department',['D01','D02','D03','D04'],lambda i:f'=INDEX(Departments!$B$2:$B$9,MATCH(A{i},Departments!$A$2:$A$9,0))',
     lambda i,c,t:f'=IFERROR(SUMIFS(s_Revenue,s_Dept,$A{i},s_Month,{c}${t})/SUMIFS(t_Target,t_Dept,$A{i},t_Month,{c}${t}),0)')
section(ws,26,'Employee achievement % by month')
heat(27,'Employee',[e['employee_id'] for e in sales_emps],lambda i:f'=INDEX(Employees!$B$2:$B$31,MATCH(A{i},Employees!$A$2:$A$31,0))',
     lambda i,c,t:f'=IFERROR(SUMIFS(s_Revenue,s_Emp,$A{i},s_Month,{c}${t})/SUMIFS(t_Target,t_Emp,$A{i},t_Month,{c}${t}),0)')
ws.add_chart(bar(ws,1,[2,3],4,5,16,'Target vs actual sales (₹)',legend=True,w=20),'H3')
widths(ws,12,19,*[14]*12); ws.column_dimensions['E'].width=15; ws.column_dimensions['F'].width=15

# ---------- Profit and loss ----------
ws=S['Profit_and_Loss']; title(ws,'Profit and Loss Report','Net profit is operating profit: before income tax, interest and depreciation.')
header(ws,4,1,['Particulars']+[None]*12+['FY Total'])
for j,m in enumerate(MONTHS,2): x=ws.cell(4,j,m); x.number_format=MON
cats=['Salaries','Office Rent','Marketing & Advertising','Logistics','IT & Software','Travel','Utilities','Training','Office Supplies','Miscellaneous']
labels=['Total Revenue','Cost of Goods Sold','Gross Profit','Gross Margin %']+cats+['Total Operating Expenses','Net Profit','Net Profit Margin %','Result']
for i,lab in enumerate(labels,5):
    strong=lab in('Total Revenue','Gross Profit','Total Operating Expenses','Net Profit','Net Profit Margin %')
    cell(ws,i,1,lab,bold=strong,bg='DDEBF7' if strong else None)
opx1,opx2=9,8+len(cats); TOT,NET,MAR,RES=opx2+1,opx2+2,opx2+3,opx2+4
for j in range(2,15):
    c=L(j); total=j==14
    put=lambda r,f,fm=INR:cell(ws,r,j,f,fm,bold=total or r in(5,7,TOT,NET,MAR),bg='DDEBF7' if r in(5,7,TOT,NET,MAR) else None)
    put(5,'=SUM(B5:M5)' if total else f'=SUMIFS(s_Revenue,s_Month,{c}$4)')
    put(6,'=SUM(B6:M6)' if total else f'=SUMIFS(s_COGS,s_Month,{c}$4)')
    put(7,f'={c}5-{c}6'); put(8,f'=IFERROR({c}7/{c}5,0)',PCT)
    for r in range(opx1,opx2+1): put(r,f'=SUM(B{r}:M{r})' if total else f'=SUMIFS(x_Amount,x_Category,$A{r},x_Month,{c}$4)')
    put(TOT,f'=SUM({c}{opx1}:{c}{opx2})'); put(NET,f'={c}7-{c}{TOT}'); put(MAR,f'=IFERROR({c}{NET}/{c}5,0)',PCT)
    put(RES,f'=IF({c}{NET}>=0,"Profit","Loss")',None)
status_cf(ws,f'B{RES}:N{RES}',[('Profit',GREEN),('Loss',RED)])
ch=BarChart(); ch.add_data(Reference(ws,min_col=1,max_col=13,min_row=NET),from_rows=True,titles_from_data=True)
ch.set_categories(Reference(ws,min_col=2,max_col=13,min_row=4)); style_chart(ch,'Monthly net profit (₹)',legend=False,w=24); ch.x_axis.number_format='mmm-yy'; ch.x_axis.tickLblPos='low'; ch.series[0].invertIfNegative=False
ws.add_chart(ch,f'A{RES+3}')
widths(ws,28,*[14]*12,16); ws.freeze_panes='B5'

# ---------- Management summary ----------
ws=S['Management_Summary']; title(ws,'NovaTech Solutions: Management Summary','Choose a month in the yellow cell. All figures update automatically.')
cell(ws,4,1,'Select month',bold=True); cell(ws,4,2,MONTHS[-1],MON,bg='FFFF00')
dv=DataValidation(type='list',formula1='=Monthly_Sales!$A$5:$A$16'); dv.add('B4'); ws.add_data_validation(dv)
header(ws,6,1,['Key Performance Indicator','Selected Month','Full Year'])
def x(sh,col): return f'=_xlfn.XLOOKUP($B$4,{sh}!$A$5:$A$16,{sh}!${col}$5:${col}$16,0)'
def pl(r): return f'=INDEX(Profit_and_Loss!$B${r}:$M${r},MATCH($B$4,Profit_and_Loss!$B$4:$M$4,0))'
kp=[('Total Revenue',x('Monthly_Sales','D'),'=Monthly_Sales!D17',INR),
 ('Revenue Growth vs Previous Month',x('Monthly_Sales','E'),'N/A',PCT),
 ('Number of Transactions',x('Monthly_Sales','B'),'=Monthly_Sales!B17',NUM),
 ('Quantity Sold',x('Monthly_Sales','C'),'=Monthly_Sales!C17',NUM),
 ('Average Sale Value','=IFERROR(B7/B9,0)','=IFERROR(C7/C9,0)',INR),
 ('Sales Target',x('Target_vs_Achievement','B'),'=Target_vs_Achievement!B17',INR),
 ('Target Achievement %',x('Target_vs_Achievement','D'),'=Target_vs_Achievement!D17',PCT),
 ('Target Status',x('Target_vs_Achievement','F'),'=Target_vs_Achievement!F17',None),
 ('Gross Profit',pl(7),'=Profit_and_Loss!N7',INR),
 ('Operating Expenses',pl(TOT),f'=Profit_and_Loss!N{TOT}',INR),
 ('Net Profit',pl(NET),f'=Profit_and_Loss!N{NET}',INR),
 ('Net Profit Margin %',pl(MAR),f'=Profit_and_Loss!N{MAR}',PCT)]
for i,(a,b,c,fm) in enumerate(kp,7): cell(ws,i,1,a,bold=True); cell(ws,i,2,b,fm); cell(ws,i,3,c,fm)
status_cf(ws,'B14:C14',rules)
section(ws,20,'Business highlights (full year)'); header(ws,21,1,['Highlight','Name / Month','Value'])
EP='Employee_Performance'; MS='Monthly_Sales'; PL='Profit_and_Loss'
def best(label,names,values,fn,fm,row):
    cell(ws,row,1,label,bold=True); cell(ws,row,3,f'={fn}({values})',fm)
    cell(ws,row,2,f'=INDEX({names},MATCH(C{row},{values},0))',MON if 'month' in label.lower() else None)
best('Best month by revenue',f'{MS}!$A$5:$A$16',f'{MS}!$D$5:$D$16','MAX',INR,22)
best('Lowest month by revenue',f'{MS}!$A$5:$A$16',f'{MS}!$D$5:$D$16','MIN',INR,23)
best('Top product by revenue',f'{MS}!$B$21:$B$32',f'{MS}!$O$21:$O$32','MAX',INR,24)
best('Top region by revenue',f'{MS}!$B$37:$B$41',f'{MS}!$O$37:$O$41','MAX',INR,25)
best('Top salesperson by revenue',f'{EP}!$B$5:$B${n2}',f'{EP}!$G$5:$G${n2}','MAX',INR,26)
best('Best target achievement',f'{EP}!$B$5:$B${n2}',f'{EP}!$I$5:$I${n2}','MAX',PCT,27)
best('Lowest target achievement',f'{EP}!$B$5:$B${n2}',f'{EP}!$I$5:$I${n2}','MIN',PCT,28)
best('Highest expense category',f'{PL}!$A${opx1}:$A${opx2}',f'{PL}!$N${opx1}:$N${opx2}','MAX',INR,29)
section(ws,31,'Key observations (generated by formulas)')
TV='Target_vs_Achievement'
obs=[f'="The company met its monthly sales target in "&COUNTIF({TV}!F5:F16,"Achieved")&" of 12 months."',
 f'="Full-year sales reached "&TEXT({TV}!D17,"0.0%")&" of target."',
 f'="Net loss months: "&COUNTIF({PL}!B{RES}:M{RES},"Loss")&". Full-year net margin: "&TEXT({PL}!N{MAR},"0.0%")&"."',
 f'=COUNTIF({EP}!P5:P{n2},"Underperformer")&" of "&COUNTA({EP}!A5:A{n2})&" salespeople are below 80% of annual target."',
 f'=COUNTIF({EP}!I{dr+1}:I{dr+8},"Missed")&" of 4 sales departments missed the annual target."',
 f'="Salaries are "&TEXT({PL}!N{opx1}/{PL}!N{TOT},"0.0%")&" of operating expenses."',
 f'="The top product gives "&TEXT(C24/C7,"0.0%")&" of annual revenue."']
for i,f in enumerate(obs,32):
    cell(ws,i,1,f); ws.merge_cells(f'A{i}:C{i}')
section(ws,40,'Monthly business performance'); header(ws,41,1,['Month','Revenue','Target','Achievement %','Net Profit','Net Margin %'])
for i,m in enumerate(MONTHS,42):
    r=i-37
    for c,(f,fm) in enumerate([(f'={MS}!A{r}',MON),(f'={MS}!D{r}',INR),(f'={TV}!B{r}',INR),(f'={TV}!D{r}',PCT),(f'={PL}!{L(i-40)}{NET}',INR),(f'={PL}!{L(i-40)}{MAR}',PCT)],1): cell(ws,i,c,f,fm)
ach_cf('D42:D53')
ws.conditional_formatting.add('E42:E53',FormulaRule(formula=['E42<0'],fill=fill(RED)))
ws.add_chart(bar(ws,1,[2,3],41,42,53,'Revenue vs target (₹)',legend=True,w=17),'H6')
ch=LineChart(); ch.add_data(Reference(ws,min_col=5,min_row=41,max_row=53),titles_from_data=True); ch.set_categories(Reference(ws,min_col=1,min_row=42,max_row=53))
style_chart(ch,'Net profit trend (₹)',legend=False,w=17); ch.series[0].smooth=False; ch.y_axis.number_format='#,##0'; ch.x_axis.number_format='mmm-yy'; ch.x_axis.tickLblPos='low'; ws.add_chart(ch,'H23')
widths(ws,34,26,18,16,16,14)

# ---------- Pivot tables and pivot charts ----------
ws=S['Pivot_Analysis']; title(ws,'Pivot Analysis','Excel pivot tables built on Cleaned_Data. To update after changing data: right-click a pivot > Refresh.')
ename={e['employee_id']:e for e in emps}; pmap={p['product_id']:p for p in prods}; rmap={r['region_id']:r['region_name'] for r in regs}; dmap={d['department_id']:d['department_name'] for d in depts}
rev=lambda r:int(r['quantity'])*int(r['unit_price'])*(100-int(r['discount_pct']))//100
fields={'Product_Name':lambda r:pmap[r['product_id']]['product_name'],'Region':lambda r:rmap[r['region_id']],'Department':lambda r:dmap[ename[r['employee_id']]['department_id']]}
items={k:sorted({f(r) for r in sales}) for k,f in fields.items()}
cache=CacheDefinition(cacheSource=CacheSource(type='worksheet',worksheetSource=WorksheetSource(ref=f'A1:X{LAST}',sheet='Cleaned_Data')),
  cacheFields=[CacheField(name=h,sharedItems=SharedItems(_fields=[Text(v=v) for v in items[h]]) if h in items else SharedItems(),numFmtId=0) for h in H],
  refreshOnLoad=True,saveData=False,createdVersion=6,refreshedVersion=6,minRefreshableVersion=3)
top=4
for n,(field,pname,label) in enumerate([('Product_Name','PivotProduct','Product'),('Region','PivotRegion','Region'),('Department','PivotDepartment','Department')]):
    its=items[field]; k=len(its); idx=H.index(field)
    totals={v:sum(rev(r) for r in sales if fields[field](r)==v) for v in its}
    header(ws,top,1,[label,'Total Revenue'])
    for i,v in enumerate(its,top+1): cell(ws,i,1,v); cell(ws,i,2,totals[v],INR)
    cell(ws,top+k+1,1,'Grand Total',bold=True); cell(ws,top+k+1,2,sum(totals.values()),INR,bold=True)
    pf=[PivotField(axis='axisRow',showAll=False,items=[FieldItem(x=i) for i in range(k)]+[FieldItem(t='default')]) if j==idx
        else PivotField(dataField=(h=='Revenue'),showAll=False) for j,h in enumerate(H)]
    pt=TableDefinition(name=pname,cacheId=0,dataCaption='Values',
        location=Location(ref=f'A{top}:B{top+k+1}',firstHeaderRow=1,firstDataRow=1,firstDataCol=1),
        pivotFields=pf,rowFields=[RowColField(x=idx)],
        rowItems=[RowColItem(x=[Index(v=i)]) for i in range(k)]+[RowColItem(t='grand',x=[Index(v=0)])],
        colItems=[RowColItem()],dataFields=[DataField(name='Total Revenue',fld=H.index('Revenue'),baseField=0,baseItem=0,numFmtId=3)],
        pivotTableStyleInfo=PivotTableStyle(name='PivotStyleMedium2',showRowHeaders=True,showColHeaders=True,showLastColumn=True),
        applyNumberFormats=False,applyBorderFormats=False,applyFontFormats=False,applyPatternFormats=False,applyAlignmentFormats=False,applyWidthHeightFormats=True,
        useAutoFormatting=True,createdVersion=6,updatedVersion=6,minRefreshableVersion=3,itemPrintTitles=True,indent=0,outline=True,outlineData=True,chartFormat=1,rowHeaderCaption=label)
    pt.cache=cache; ws.add_pivot(pt)
    ch=bar(ws,1,[2],top,top+1,top+k,f'Pivot chart: revenue by {label.lower()}',horizontal=True,h=max(6.5,k*.62))
    ch.pivotSource=PivotSource(name=f'Pivot_Analysis!{pname}',fmtId=0); ws.add_chart(ch,f'D{top}')
    top+=max(k+5,16 if k<10 else 19)
widths(ws,32,18)

# ---------- Cleaning log and help ----------
ws=S['Cleaning_Log']; title(ws,'Data Cleaning Log','Every change made between the raw export and Cleaned_Data')
section(ws,4,'Record reconciliation'); header(ws,5,1,['Check','Count','',''])
for i,(a,f) in enumerate([('Raw records',f'=COUNTA(Raw_Data!A2:A{RL})'),('Duplicates removed',f'=COUNTIF(Raw_Data!N2:N{RL},"Remove*")'),
  ('Invalid records rejected',f'=COUNTIF(Raw_Data!N2:N{RL},"Reject*")'),('Expected clean records','=B6-B7-B8'),('Actual records in Cleaned_Data',f'=COUNTA(Cleaned_Data!A2:A{LAST})'),
  ('Reconciliation result','=IF(B9=B10,"MATCHED","CHECK")')],6): cell(ws,i,1,a,bold=True); cell(ws,i,2,f)
header(ws,13,1,['Raw Sheet Row','Transaction ID','Issue Found','Action Taken'])
for i,r in enumerate(log,14):
    for c,v in enumerate([int(r['raw_excel_row']),r['transaction_id'],r['issue_found'],r['action_taken']],1): cell(ws,i,c,v)
widths(ws,30,16,46,36); ws.auto_filter.ref=f'A13:D{13+len(log)}'
ws=S['How_To_Use']; title(ws,'How to use this workbook','Company and data are simulated for portfolio practice.')
header(ws,4,1,['Sheet','What to do'])
for i,(a,b) in enumerate([('Management_Summary','Choose a month in B4. Read KPIs, highlights and observations.'),('Daily_Sales','Choose a date in B4.'),
 ('Weekly_Sales / Monthly_Sales','Read only. Filter if needed.'),('Employee_Performance','Read the category column; review red rows first.'),
 ('Target_vs_Achievement','Green 100%+, amber 90-99%, red below 90%.'),('Profit_and_Loss','Columns are months; last column is the full year.'),
 ('Pivot_Analysis','Right-click > Refresh. Drag fields in the PivotTable pane to try other views.'),
 ('Raw_Data / Cleaned_Data','Do not overwrite Raw_Data. Audit_Status shows each row\'s problem.'),
 ('Adding new sales','Formulas cover Cleaned_Data rows 2 to %d. To add rows, extend the named ranges (Formulas > Name Manager) and the pivot source.'%LAST),
 ('Excel version','XLOOKUP needs Microsoft 365 or Excel 2021 or later.'),('Yellow cells','Cells you can change.')],5):
    cell(ws,i,1,a,bold=True); cell(ws,i,2,b).alignment=Alignment(wrap_text=True,vertical='top')
widths(ws,30,100)

for ws in wb:
    ws.page_setup.orientation='landscape'; ws.page_setup.paperSize=9; ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.fitToHeight=0
wb.active=wb.sheetnames.index('Management_Summary')
wb.views[0].firstSheet=0
for ws in wb: ws.sheet_view.tabSelected = ws.title=='Management_Summary'
wb.save(OUT)
