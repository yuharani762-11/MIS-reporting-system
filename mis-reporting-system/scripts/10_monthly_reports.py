"""Creates one management PDF per month: KPIs, departments, salespeople, products, regions, P&L, weekly and daily sales."""
import pandas as pd
from pathlib import Path
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer, PageBreak
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
ROOT=Path(__file__).resolve().parents[1]; d=ROOT/'01_Data'/'Cleaned'; OUT=ROOT/'04_Monthly_MIS_Reports'
# A font that has the rupee sign (Linux first, then Windows)
import os
pick=lambda *paths:next(f for f in paths if os.path.exists(f))
pdfmetrics.registerFont(TTFont('F',pick('/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf','C:/Windows/Fonts/arial.ttf')))
pdfmetrics.registerFont(TTFont('FB',pick('/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf','C:/Windows/Fonts/arialbd.ttf')))
r=lambda n:pd.read_csv(d/f'{n}.csv')
s=r('sales');p=r('products');e=r('employees');x=r('expenses');t=r('targets');dp=r('departments');rg=r('regions')
s=s.merge(p[['product_id','product_name','unit_cost']]).merge(e[['employee_id','employee_name','department_id']]).merge(dp[['department_id','department_name']]).merge(rg[['region_id','region_name']])
s['revenue']=s.quantity*s.unit_price*(100-s.discount_pct)//100; s['cogs']=s.quantity*s.unit_cost
s['date']=pd.to_datetime(s.transaction_date); s['m']=s.date.dt.strftime('%Y-%m'); t['m']=t.month_start.str[:7]; x['m']=x.expense_date.str[:7]
t=t.merge(e[['employee_id','employee_name','department_id']]).merge(dp[['department_id','department_name']])
NAVY=colors.HexColor('#1F3864')
H1=ParagraphStyle('h1',fontName='FB',fontSize=15,textColor=NAVY,spaceAfter=2,leading=19)
H2=ParagraphStyle('h2',fontName='FB',fontSize=10.5,textColor=NAVY,spaceBefore=9,spaceAfter=4,keepWithNext=1)
B=ParagraphStyle('b',fontName='F',fontSize=8.5,leading=12)
def inr(v):
    neg=v<0; n=str(int(round(abs(v))))
    if len(n)>3:
        head,tail=n[:-3],n[-3:]; parts=[]
        while len(head)>2: parts.insert(0,head[-2:]); head=head[:-2]
        n=','.join([head]+parts+[tail])
    return ('-' if neg else '')+'₹'+n
pc=lambda v:f'{v*100:.1f}%'
def table(rows,widths,status_col=None,total=False):
    tb=Table(rows,colWidths=widths,repeatRows=1,hAlign='LEFT')
    st=[('FONTNAME',(0,0),(-1,-1),'F'),('FONTSIZE',(0,0),(-1,-1),8),('BACKGROUND',(0,0),(-1,0),NAVY),('TEXTCOLOR',(0,0),(-1,0),colors.white),('FONTNAME',(0,0),(-1,0),'FB'),
        ('GRID',(0,0),(-1,-1),0.4,colors.HexColor('#BFBFBF')),('ALIGN',(1,0),(-1,-1),'RIGHT'),('TOPPADDING',(0,0),(-1,-1),2),('BOTTOMPADDING',(0,0),(-1,-1),2)]
    if total: st+=[('FONTNAME',(0,-1),(-1,-1),'FB'),('BACKGROUND',(0,-1),(-1,-1),colors.HexColor('#DDEBF7'))]
    if status_col is not None:
        for i,row in enumerate(rows[1:],1):
            c={'Achieved':'#C6EFCE','Near Target':'#FFEB9C','Below Target':'#FFC7CE','Loss':'#FFC7CE'}.get(row[status_col])
            if c: st.append(('BACKGROUND',(status_col,i),(status_col,i),colors.HexColor(c)))
    tb.setStyle(TableStyle(st)); return tb
status=lambda a:'Achieved' if a>=1 else 'Near Target' if a>=0.9 else 'Below Target'
M=sorted(s.m.unique()); prev=None
def foot(c,doc):
    c.setFont('F',7); c.setFillColor(colors.grey); c.drawString(36,22,'NovaTech Solutions (simulated data) | Monthly MIS Report'); c.drawRightString(A4[0]-36,22,f'Page {doc.page}')
for m in M:
    a=s[s.m==m]; tm=t[t.m==m]; xm=x[x.m==m]; name=pd.Timestamp(m+'-01').strftime('%B %Y')
    rev=a.revenue.sum(); cogs=a.cogs.sum(); gp=rev-cogs; opex=xm.amount.sum(); net=gp-opex; tgt=tm.target_amount.sum()
    k=dict(rev=rev,txn=len(a),qty=a.quantity.sum(),ach=rev/tgt,net=net)
    f=[Paragraph(f'Monthly MIS Report: {name}',H1),Paragraph('Prepared by: MIS Department | Source: cleaned sales, target and expense records',B),Paragraph('Key performance indicators',H2)]
    def chg(key): return '-' if prev is None else f'{(k[key]-prev[key])/abs(prev[key])*100:+.1f}%'
    f.append(table([['KPI','This month','Previous month','Change'],['Revenue',inr(rev),'-' if prev is None else inr(prev['rev']),chg('rev')],
      ['Transactions',f"{len(a)}",'-' if prev is None else str(prev['txn']),chg('txn')],['Quantity sold',f"{k['qty']}",'-' if prev is None else str(prev['qty']),chg('qty')],
      ['Target achievement',pc(k['ach']),'-' if prev is None else pc(prev['ach']),'-' if prev is None else f"{(k['ach']-prev['ach'])*100:+.1f} pts"],
      ['Net profit',inr(net),'-' if prev is None else inr(prev['net']),'-' if prev is None else inr(net-prev['net'])]],[150,120,120,80]))
    dep=pd.DataFrame({'t':tm.groupby('department_name').target_amount.sum(),'a':a.groupby('department_name').revenue.sum()}).fillna(0)
    emp=pd.DataFrame({'t':tm.groupby('employee_name').target_amount.sum(),'a':a.groupby('employee_name').revenue.sum()}).fillna(0); emp['p']=emp.a/emp.t; emp=emp.sort_values('p',ascending=False)
    top=a.groupby('product_name').revenue.sum().sort_values(ascending=False)
    f.append(Paragraph('Highlights',H2))
    for line in [f'Monthly target {status(rev/tgt).lower().replace("achieved","was achieved").replace("near target","was nearly reached").replace("below target","was not reached")}: {pc(rev/tgt)} of {inr(tgt)}.',
        f'{top.index[0]} was the top product with {inr(top.iloc[0])} ({pc(top.iloc[0]/rev)} of revenue).',
        f'Highest achievement: {emp.index[0]} ({pc(emp.p.iloc[0])}). Lowest: {emp.index[-1]} ({pc(emp.p.iloc[-1])}).',
        f"{int((emp.p<0.8).sum())} of {len(emp)} salespeople were below 80% of their monthly target.",
        f"The month closed with a net {'profit' if net>=0 else 'loss'} of {inr(abs(net))} (margin {pc(net/rev)})."]:
        f.append(Paragraph('• '+line,B))
    f.append(Paragraph('Profit and loss',H2))
    f.append(table([['Line item','Amount','% of revenue'],['Revenue',inr(rev),'100.0%'],['Cost of goods sold',inr(cogs),pc(cogs/rev)],['Gross profit',inr(gp),pc(gp/rev)],['Operating expenses',inr(opex),pc(opex/rev)],['Net profit (before tax)',inr(net),pc(net/rev)]],[210,130,90],total=True))
    f.append(Paragraph('Department target vs achievement',H2))
    f.append(table([['Department','Target','Actual','Achievement','Gap','Status']]+[[n,inr(v.t),inr(v.a),pc(v.a/v.t),inr(v.a-v.t),status(v.a/v.t)] for n,v in dep.iterrows()]+[['Total',inr(tgt),inr(rev),pc(rev/tgt),inr(rev-tgt),status(rev/tgt)]],[115,85,85,70,85,75],5,True))
    f.append(Paragraph('Operating expenses by category',H2))
    ex=xm.groupby('category').amount.sum().sort_values(ascending=False)
    f.append(table([['Category','Amount','Share']]+[[n,inr(v),pc(v/opex)] for n,v in ex.items()]+[['Total',inr(opex),'100.0%']],[210,130,90],total=True))
    f.append(PageBreak()); f.append(Paragraph('Salesperson performance',H2))
    f.append(table([['Salesperson','Target','Actual','Achievement','Status']]+[[n,inr(v.t),inr(v.a),pc(v.p),status(v.p)] for n,v in emp.iterrows()],[150,100,100,80,85],4))
    f.append(Paragraph('Product-wise sales',H2))
    pr=a.groupby('product_name').agg(q=('quantity','sum'),v=('revenue','sum')).sort_values('v',ascending=False)
    f.append(table([['Product','Quantity','Revenue','Share']]+[[n,str(int(v.q)),inr(v.v),pc(v.v/rev)] for n,v in pr.iterrows()],[230,70,120,70]))
    f.append(Paragraph('Region-wise sales',H2))
    rr=a.groupby('region_name').agg(n=('revenue','size'),v=('revenue','sum')).sort_values('v',ascending=False)
    f.append(table([['Region','Transactions','Revenue','Share']]+[[n,str(int(v.n)),inr(v.v),pc(v.v/rev)] for n,v in rr.iterrows()],[230,70,120,70]))
    f.append(Paragraph('Weekly sales (weeks start on Monday; part weeks show this month only)',H2))
    wk=a.groupby(a.date-pd.to_timedelta(a.date.dt.weekday,unit='D')).agg(n=('revenue','size'),q=('quantity','sum'),v=('revenue','sum'))
    f.append(table([['Week starting','Transactions','Quantity','Revenue']]+[[i.strftime('%d %b %Y'),str(int(v.n)),str(int(v.q)),inr(v.v)] for i,v in wk.iterrows()],[150,90,90,120]))
    f.append(Paragraph('Daily sales (days with at least one sale)',H2))
    dd=a.groupby('date').agg(n=('revenue','size'),q=('quantity','sum'),v=('revenue','sum'))
    f.append(table([['Date','Transactions','Quantity','Revenue']]+[[i.strftime('%d %b %Y (%a)'),str(int(v.n)),str(int(v.q)),inr(v.v)] for i,v in dd.iterrows()],[150,90,90,120]))
    SimpleDocTemplate(str(OUT/f'MIS_Report_{m}.pdf'),pagesize=A4,leftMargin=36,rightMargin=36,topMargin=34,bottomMargin=36,title=f'NovaTech MIS Report {name}').build(f,onFirstPage=foot,onLaterPages=foot)
    prev=k
print('created',len(M))
