"""Cross-checks the Excel workbook values against the MySQL query outputs."""
import csv, glob, datetime as dt
from pathlib import Path
from openpyxl import load_workbook
ROOT=Path(__file__).resolve().parents[1]
wb=load_workbook(ROOT/'02_Excel'/'NovaTech_MIS_Workbook.xlsx',data_only=True,read_only=True)
if wb['Monthly_Sales']['D5'].value is None:
    raise SystemExit('The workbook has no calculated values yet. Open it in Excel, press Ctrl+S, close it, then run this again.')
def rows(s): return [list(r) for r in wb[s].iter_rows(values_only=True)]
def q(n): return list(csv.DictReader(open(glob.glob(str(ROOT/'03_SQL'/'query_outputs'/f'Q{n:02d}_*.csv'))[0],encoding='utf-8')))
checks=[]
def check(name,a,b,tol=1):
    ok=len(a)==len(b) and all(abs(float(x)-float(y))<=tol for x,y in zip(a,b)); checks.append((name,ok,len(a)))
MS=rows('Monthly_Sales'); EP=rows('Employee_Performance'); PL=rows('Profit_and_Loss'); TV=rows('Target_vs_Achievement'); DS=rows('Daily_Sales')
col=lambda R,a,b,c:[R[i][c] for i in range(a-1,b)]
check('Monthly revenue',col(MS,5,16,3),[r['revenue'] for r in q(2)])
check('Monthly growth %',[v*100 for v in col(MS,6,16,4)],[r['growth_pct'] for r in q(2)[1:]],0.01)
d={r['employee_name']:r for r in q(3)}; e=[r for r in EP[4:26]]
check('Employee revenue',[r[6] for r in e],[d[r[1]]['total_revenue'] for r in e])
check('Employee transactions',[r[4] for r in e],[d[r[1]]['transactions'] for r in e],0)
check('Employee selling days',[r[10] for r in e],[d[r[1]]['selling_days'] for r in e],0)
check('Monthly target',col(TV,5,16,1),[r['target'] for r in q(5)])
check('Monthly achievement %',[v*100 for v in col(TV,5,16,3)],[r['achievement_pct'] for r in q(5)],0.01)
pm={r['product_name']:r for r in q(8)}; check('Product revenue',[r[14] for r in MS[20:32]],[pm[r[1]]['revenue'] for r in MS[20:32]])
rm={r['region_name']:r for r in q(9)}; check('Region revenue',[r[14] for r in MS[36:41]],[rm[r[1]]['revenue'] for r in MS[36:41]])
dmap={r['department_name']:r for r in q(4)}
depts=[r for r in EP if r and r[1] in dmap and r[0] and str(r[0]).startswith('D')]
check('Department revenue',[r[4] for r in depts],[dmap[r[1]]['revenue'] for r in depts])
march={r['transaction_date']:r for r in q(1)}
dm=[r for r in DS[9:] if isinstance(r[0],dt.datetime) and r[0].strftime('%Y-%m')=='2026-03' and r[2]]
check('Daily revenue (March)',[r[4] for r in dm],[march[r[0].strftime('%Y-%m-%d')]['total_revenue'] for r in dm])
check('Daily grand total',[sum(r[4] for r in DS[9:] if isinstance(r[0],dt.datetime))],[sum(float(r['revenue']) for r in q(2))])
P={r[0]:r for r in PL if r and r[0]}
for label,key in [('Total Revenue','revenue'),('Cost of Goods Sold','cogs'),('Gross Profit','gross_profit'),('Total Operating Expenses','operating_expenses'),('Net Profit','net_profit')]:
    check('P&L '+label,P[label][1:13],[r[key] for r in q(12)])
for n,ok,k in checks: print(('PASS' if ok else 'FAIL'),n,f'({k} values)')
print(f'{sum(c[1] for c in checks)}/{len(checks)} checks passed')
