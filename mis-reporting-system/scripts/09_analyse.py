"""Calculates every business finding from the cleaned data and saves findings.json."""
import pandas as pd, json
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]; d=ROOT/'01_Data'/'Cleaned'
r=lambda n:pd.read_csv(d/f'{n}.csv')
s=r('sales');p=r('products');e=r('employees');x=r('expenses');t=r('targets');dp=r('departments');rg=r('regions')
s=s.merge(p,on='product_id',suffixes=('','_list')).merge(e[['employee_id','employee_name','department_id']],on='employee_id').merge(dp[['department_id','department_name']],on='department_id').merge(rg[['region_id','region_name']],on='region_id')
s['revenue']=s.quantity*s.unit_price*(100-s.discount_pct)//100; s['cogs']=s.quantity*s.unit_cost; s['gp']=s.revenue-s.cogs
s['gross']=s.quantity*s.unit_price; s['discount']=s.gross-s.revenue
s['m']=s.transaction_date.str[:7]; t['m']=t.month_start.str[:7]; x['m']=x.expense_date.str[:7]
M=sorted(s.m.unique())
mo=pd.DataFrame({'transactions':s.groupby('m').size(),'quantity':s.groupby('m').quantity.sum(),'revenue':s.groupby('m').revenue.sum(),'cogs':s.groupby('m').cogs.sum(),
  'target':t.groupby('m').target_amount.sum(),'opex':x.groupby('m').amount.sum()}).loc[M]
mo['gross_profit']=mo.revenue-mo.cogs; mo['net']=mo.gross_profit-mo.opex; mo['ach']=mo.revenue/mo.target; mo['gm']=mo.gross_profit/mo.revenue; mo['nm']=mo.net/mo.revenue; mo['growth']=mo.revenue.pct_change()
def grp(key):
    g=s.groupby(key).agg(revenue=('revenue','sum'),gp=('gp','sum'),quantity=('quantity','sum'),transactions=('revenue','size'))
    g['margin']=g.gp/g.revenue; g['share']=g.revenue/g.revenue.sum(); return g.sort_values('revenue',ascending=False)
prod=grp('product_name'); cat=grp('category'); reg=grp('region_name'); cust=grp('customer_type')
reg['people']=s.groupby('region_name').employee_id.nunique(); reg['per_person']=reg.revenue/reg.people
emp=grp('employee_id'); emp['target']=t.groupby('employee_id').target_amount.sum(); emp['ach']=emp.revenue/emp.target
emp=emp.join(e.set_index('employee_id')[['employee_name','department_id','designation','monthly_salary']]).join(dp.set_index('department_id').department_name,on='department_id')
emp['avg_sale']=emp.revenue/emp.transactions; emp=emp.sort_values('ach',ascending=False)
dep=emp.groupby('department_name').agg(revenue=('revenue','sum'),target=('target','sum'),people=('revenue','size'),transactions=('transactions','sum'),gp=('gp','sum'))
dep['ach']=dep.revenue/dep.target; dep['gap']=dep.revenue-dep.target; dep=dep.sort_values('ach',ascending=False)
dm=s.groupby(['department_name','m']).revenue.sum()
tm=t.merge(e[['employee_id','department_id']]).merge(dp[['department_id','department_name']]).groupby(['department_name','m']).target_amount.sum()
dep['months_missed']=((dm.reindex(tm.index).fillna(0))<tm).groupby(level=0).sum()
exp=x.groupby('category').amount.sum().sort_values(ascending=False)
half={k:{c:int(mo.loc[ms,c].sum()) for c in ['revenue','gross_profit','opex','net','target']} for k,ms in [('H1',M[:6]),('H2',M[6:])]}
T={k:int(mo[k].sum()) for k in ['transactions','quantity','revenue','cogs','gross_profit','opex','net','target']}
T.update(ach=T['revenue']/T['target'],gm=T['gross_profit']/T['revenue'],nm=T['net']/T['revenue'],avg_sale=T['revenue']/T['transactions'],discount=int(s.discount.sum()))
low=emp[emp.ach<0.8]
# what-if estimates (arithmetic only; assumptions stated in the report)
opp={'lift_low_to_80':int((low.target*0.8-low.revenue).sum()),
     'lift_low_to_80_gp':int(((low.target*0.8-low.revenue)*T['gm']).sum()),
     'discount_1pt':int(round(s.gross.sum()*0.01)),
     'software_services_5pct_gp':int(T['revenue']*0.05*((cat.loc[['Software','Services']].gp.sum()/cat.loc[['Software','Services']].revenue.sum())-T['gm']))}
disc=s.groupby('discount_pct').apply(lambda g:pd.Series({'transactions':len(g),'revenue':g.revenue.sum(),'margin':g.gp.sum()/g.revenue.sum()}),include_groups=False)
rec=lambda f:json.loads(f.reset_index().to_json(orient='records'))
out=dict(totals=T,half=half,months=rec(mo.rename_axis('m')),products=rec(prod),categories=rec(cat),regions=rec(reg),customers=rec(cust),
  employees=rec(emp),departments=rec(dep),expenses=rec(exp),discounts=rec(disc),opportunities=opp)
(ROOT/'05_Business_Analysis'/'findings.json').write_text(json.dumps(out,indent=1),encoding='utf-8')
pd.set_option('display.width',200)
for n,f in [('totals',pd.Series(T)),('half',pd.DataFrame(half)),('months',mo.round(3)),('prod',prod.round(3)),('cat',cat.round(3)),('reg',reg.round(3)),('cust',cust.round(3)),('emp',emp[['employee_name','department_name','revenue','ach','avg_sale','transactions']].round(3)),('dep',dep.round(3)),('exp',exp),('disc',disc.round(3)),('opp',pd.Series(opp))]:
    print('\n##',n); print(f.to_string())
