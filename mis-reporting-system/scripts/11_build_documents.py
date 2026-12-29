"""Builds the recommendations report and project documentation (Word) from findings.json."""
import json, re, csv
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from openpyxl import load_workbook
ROOT=Path(__file__).resolve().parents[1]
J=json.loads((ROOT/'05_Business_Analysis'/'findings.json').read_text(encoding='utf-8')); T=J['totals']; O=J['opportunities']
NAVY=RGBColor(0x1F,0x38,0x64)
def cr(v): return f'₹{v/1e7:.2f} crore'
def lk(v): return f'₹{v/1e5:.1f} lakh'
pc=lambda v:f'{v*100:.1f}%'
MN={'04':'April 2025','05':'May 2025','06':'June 2025','07':'July 2025','08':'August 2025','09':'September 2025','10':'October 2025','11':'November 2025','12':'December 2025','01':'January 2026','02':'February 2026','03':'March 2026'}
mn=lambda m:MN[m[5:]]
def new():
    d=Document()
    st=d.styles['Normal']; st.font.name='Arial'; st.font.size=Pt(11)
    for n,sz in [('Title',22),('Heading 1',15),('Heading 2',12)]:
        h=d.styles[n]; h.font.name='Arial'; h.font.size=Pt(sz); h.font.color.rgb=NAVY
        rf=h.element.rPr.find(qn('w:rFonts'))
        if rf is not None:
            for a in list(rf.attrib): del rf.attrib[a]
            rf.set(qn('w:ascii'),'Arial'); rf.set(qn('w:hAnsi'),'Arial')
    s=d.sections[0]; s.page_width,s.page_height=Cm(21),Cm(29.7)
    for a in ('left_margin','right_margin','top_margin','bottom_margin'): setattr(s,a,Cm(2))
    return d
def shade(c,color):
    x=OxmlElement('w:shd'); x.set(qn('w:val'),'clear'); x.set(qn('w:fill'),color); c._tc.get_or_add_tcPr().append(x)
def table(d,rows,widths):
    t=d.add_table(rows=len(rows),cols=len(rows[0])); t.style='Table Grid'; t.autofit=False
    for i,r in enumerate(rows):
        for j,v in enumerate(r):
            c=t.cell(i,j); c.width=Cm(widths[j]); c.text=str(v); run=c.paragraphs[0].runs[0]; run.font.size=Pt(9)
            if i==0: run.font.bold=True; run.font.color.rgb=RGBColor(255,255,255); shade(c,'1F3864')
    for j,g in enumerate(t._tbl.tblGrid.findall(qn('w:gridCol'))): g.set(qn('w:w'),str(int(widths[j]*567)))
    h=OxmlElement('w:tblHeader'); t.rows[0]._tr.get_or_add_trPr().append(h)
    d.add_paragraph()
def bullets(d,items,style='List Bullet'):
    for i in items: d.add_paragraph(i,style=style)
def code(d,text):
    p=d.add_paragraph(); r=p.add_run(text); r.font.name='Consolas'; r.font.size=Pt(8.5)

months=J['months']; best=max(months,key=lambda m:m['revenue']); worst=min(months,key=lambda m:m['revenue'])
prod=J['products']; topgp=max(prod,key=lambda p:p['gp']); emp=J['employees']; low=[e for e in emp if e['ach']<0.8]
toprev=max(emp,key=lambda e:e['revenue']); topach=emp[0]; dep=J['departments']; missed=[x for x in dep if x['ach']<1]
exp=J['expenses']; disc=J['discounts']; cats={c['category']:c for c in J['categories']}; reg=J['regions']
breakeven=T['opex']/12/T['gm']
losses=[m for m in months if m['net']<0]
FIND=[('Best-performing month',f"{mn(best['m'])}: revenue {cr(best['revenue'])}, {pc(best['ach'])} of target, net profit {lk(best['net'])}."),
('Lowest-performing month',f"{mn(worst['m'])}: revenue {cr(worst['revenue'])}, {pc(worst['ach'])} of target, net loss {lk(-worst['net'])}."),
('Highest revenue product',f"{prod[0]['product_name']}: {cr(prod[0]['revenue'])} ({pc(prod[0]['share'])} of sales) at a gross margin of {pc(prod[0]['margin'])}. {topgp['product_name']} earns the most gross profit: {lk(topgp['gp'])}."),
('Best-performing employee',f"By revenue: {toprev['employee_name']} ({cr(toprev['revenue'])}). By target achievement: {topach['employee_name']} ({pc(topach['ach'])})."),
('Underperforming employees (below 80%)',', '.join(f"{e['employee_name']} ({pc(e['ach'])})" for e in sorted(low,key=lambda e:e['ach']))+'.'),
('Departments missing annual target',', '.join(f"{x['department_name']} ({pc(x['ach'])}, short {lk(-x['gap'])})" for x in missed)+'.'),
('Highest expense categories',', '.join(f"{e['category']} {lk(e['amount'])} ({pc(e['amount']/T['opex'])})" for e in exp[:4])+'.'),
('Profitability trend',f"Full-year net profit {cr(T['net'])} ({pc(T['nm'])} margin). First half {lk(J['half']['H1']['net'])}, second half {lk(J['half']['H2']['net'])}. Loss month: {', '.join(mn(m['m']) for m in losses)}. December and March were the strongest.")]

RECS=[
('1. Put a 90-day improvement plan on the six salespeople below 80%',
 f"Evidence: {len(low)} of {len(emp)} salespeople are below 80% of annual target. Bringing each to 80% would add about {lk(O['lift_low_to_80'])} of revenue and {lk(O['lift_low_to_80_gp'])} of gross profit (at the company average margin).",
 'Action: agree weekly deal-count and deal-value goals, pair each person with a top performer, review monthly. Check whether territory or target level is also a cause.','Sales Managers','Monthly achievement % per person'),
('2. Review Online and Retail Sales pipelines and targets',
 'Evidence: '+'; '.join(f"{x['department_name']} {pc(x['ach'])}, target missed in {x['months_missed']} of 12 months" for x in dep if x['department_name'] in('Online Sales','Retail Sales'))+'.',
 'Action: hold a fortnightly pipeline review; test whether targets match the available market before the next financial year.','Department Heads','Department achievement %'),
('3. Require approval for discounts above 5%',
 f"Evidence: discounts totalled {lk(T['discount'])}. Sales at 0% discount earned {pc(disc[0]['margin'])} gross margin; sales at 10% earned {pc(disc[-1]['margin'])}. Each 1 point of average discount saved is worth up to {lk(O['discount_1pt'])}, if no sales are lost.",
 'Action: manager approval above 5%, finance approval above 8%; report discount % by salesperson each week.','Sales Heads and Finance','Average discount %'),
('4. Sell more software and services with hardware',
 f"Evidence: Software margin is {pc(cats['Software']['margin'])} and Services {pc(cats['Services']['margin'])}, against {pc(cats['Hardware']['margin'])} for Hardware. Moving 5% of revenue from the average mix into software and services would add about {lk(O['software_services_5pct_gp'])} of gross profit.",
 'Action: bundle endpoint security, cloud backup and maintenance contracts with laptop and server quotations.','Product and Sales','Software + services share of revenue'),
('5. Protect the weak months',
 f"Evidence: at the average gross margin the company needs about {cr(breakeven)} of sales a month to cover operating expenses. {mn(worst['m'])} reached {cr(worst['revenue'])} and made a loss.",
 'Action: from November, build the January and February pipeline (renewals, maintenance contracts); flag any month forecast below the break-even level.','Sales and Finance','Monthly revenue against break-even'),
('6. Share North region practices with West and Central',
 'Evidence: revenue per salesperson is '+', '.join(f"{r['region_name']} {lk(r['per_person'])}" for r in reg)+'.',
 'Action: compare account lists, deal sizes and visit plans between regions before adding headcount.','Regional Managers','Revenue per salesperson'),
('7. Fix data entry at source',
 'Evidence: of 1,245 exported rows, 30 were duplicates and 15 could not be used; others needed missing values or formats corrected.',
 'Action: make quantity, price and employee ID mandatory, use drop-down lists, block duplicate transaction IDs.','MIS Executive and IT','Rejected rows per month')]
LIMITS=['The data is simulated for portfolio practice, so these findings describe the simulated company only.',
 'Only one financial year is available, so seasonal patterns cannot be confirmed.',
 'The what-if figures are simple arithmetic, not forecasts.',
 'Net profit is before income tax, interest and depreciation.',
 'Marketing spend is not linked to individual sales, so its return cannot be measured.']

# ---- recommendations report ----
d=new(); d.add_heading('NovaTech Solutions: Business Recommendations Report',0)
d.add_paragraph('Financial year April 2025 to March 2026 | Prepared by the MIS Department | Simulated data')
d.add_heading('Summary',1)
d.add_paragraph(f"Sales were {cr(T['revenue'])} against a target of {cr(T['target'])} ({pc(T['ach'])}). Gross profit was {cr(T['gross_profit'])} ({pc(T['gm'])}) and net profit {cr(T['net'])} ({pc(T['nm'])}). The margin is thin, so price discipline, product mix and the weaker sales teams deserve attention first.")
d.add_heading('Key findings',1); table(d,[['Area','Finding']]+[list(f) for f in FIND],[4.5,12.5])
d.add_heading('Recommendations',1)
for h,ev,ac,owner,kpi in RECS:
    d.add_heading(h,2); d.add_paragraph(ev); d.add_paragraph(ac); d.add_paragraph(f'Owner: {owner}. Measure: {kpi}.')
d.add_heading('Limits of this analysis',1); bullets(d,LIMITS)
d.save(ROOT/'05_Business_Analysis'/'Business_Recommendations_Report.docx')

# ---- exact formulas taken from the workbook itself ----
wb=load_workbook(ROOT/'02_Excel'/'NovaTech_MIS_Workbook.xlsx')
F=[('Raw_Data','L2','Flags a repeated transaction ID'),('Raw_Data','N2','Nested IF that gives each raw row an audit status'),
('Cleaned_Data','K2','XLOOKUP: employee name from employee ID'),('Cleaned_Data','L2','VLOOKUP: department ID'),('Cleaned_Data','M2','INDEX and MATCH: department name'),
('Cleaned_Data','R2','Revenue after discount'),('Cleaned_Data','U2','Date function: first day of the month'),('Cleaned_Data','V2','Date function: Monday of the week'),
('Daily_Sales','C10','COUNTIFS: transactions on a date'),('Daily_Sales','E10','SUMIFS: revenue on a date'),('Daily_Sales','F10','IFERROR: avoids divide-by-zero'),
('Monthly_Sales','E6','Month-on-month growth'),('Monthly_Sales','C21','SUMIFS with two conditions (product and month)'),
('Employee_Performance','I5','Achievement %'),('Employee_Performance','O5','RANK by achievement'),('Employee_Performance','P5','Nested IF: performance category'),
('Target_vs_Achievement','F5','Nested IF: target status'),('Profit_and_Loss','B9','Expense of one category in one month'),
('Management_Summary','B7','XLOOKUP of the selected month'),('Management_Summary','B15','INDEX and MATCH across columns'),('Management_Summary','B22','Name of the best month')]
FORMULAS=[(s,c,wb[s][c].value.replace('_xlfn.',''),t) for s,c,t in F]
(ROOT/'07_Documentation'/'Excel_Formulas.md').write_text('# Exact Excel formulas used\n\nCopied from the workbook. Named ranges such as `s_Revenue` are listed under Formulas > Name Manager.\n\n'+
  ''.join(f'## {s}!{c}: {t}\n\n```excel\n{f}\n```\n\n' for s,c,f,t in FORMULAS),encoding='utf-8')

# ---- project documentation ----
d=new(); d.add_heading('Integrated Sales & Business Operations MIS Reporting System',0)
d.add_paragraph('Project documentation | NovaTech Solutions (fictional company, simulated data)')
d.add_heading('1. Project overview',1); d.add_paragraph('A reporting system that turns raw sales, target and expense records into daily, weekly and monthly management reports using Microsoft Excel, MySQL and PowerPoint. Python scripts generate the simulated data and rebuild the files.')
d.add_heading('2. Business problem statement',1); d.add_paragraph('Management needs accurate, timely figures on sales, revenue, productivity, target achievement, expenses and profit. The raw export has duplicates, missing values and mixed formats, so totals taken from it directly would be wrong.')
d.add_heading('3. Project objectives',1); bullets(d,['Build one clean, consistent dataset.','Automate daily, weekly and monthly reports.','Track achievement by employee, department and company.','Show profit and loss by month.','Turn results into actions for management.'])
d.add_heading('4. Tools and technologies',1); table(d,[['Tool','Used for'],['Microsoft Excel (365 or 2021+)','Cleaning checks, formulas, pivot tables, charts, validation'],['MySQL 8','Database, keys, view and reporting queries'],['Microsoft PowerPoint','Management presentation'],['Python (pandas, openpyxl, reportlab, python-docx)','Data generation and file building']],[7,10])
d.add_heading('5. Dataset description',1)
table(d,[['Table','Records','Key','Links to'],['departments',8,'department_id','-'],['regions',5,'region_id','-'],['employees','30 (22 in sales)','employee_id','departments, regions'],['products',12,'product_id','-'],['sales (cleaned)','1,200','transaction_id','employees, products, regions'],['targets',264,'target_id','employees'],['expenses',len(list(csv.reader(open(ROOT/'01_Data'/'Cleaned'/'expenses.csv',encoding='utf-8'))))-1,'expense_id','departments']],[4,3.5,3.5,6])
d.add_heading('Business rules',2); bullets(d,['Revenue = quantity × unit price × (1 − discount %).','COGS = quantity × product unit cost.','Gross profit = revenue − COGS. Net profit = gross profit − operating expenses.','Achievement % = actual revenue ÷ target.','Status: Achieved at 100% or more, Near Target from 90%, otherwise Below Target.','Employee category: Top Performer 110%+, On Target 95%+, Needs Improvement 80%+, else Underperformer.'])
d.add_heading('Cleaning rules',2); table(d,[['Problem','Treatment'],['Duplicate transaction ID (30)','Removed'],['Missing or invalid quantity (10)','Rejected'],['Unknown employee ID (3), date outside the year (2)','Rejected'],['Text dates (60)','Converted to real dates'],['Spaces or wrong case (40)','Trimmed and standardised'],['Missing region (18) or price (15)','Filled from master data'],['Missing discount (20)','Set to 0% (assumption)'],['Missing payment mode (10)','Set to Not Specified']],[9,8])
d.add_heading('6. Excel formulas',1)
for s,c,f,t in FORMULAS: d.add_heading(f'{s}!{c}: {t}',2); code(d,f)
d.add_heading('7. SQL queries',1)
sys_q=(ROOT/'03_SQL'/'SQL_Queries_Explained.md').read_text(encoding='utf-8')
for blk in re.split(r'^## ',sys_q,flags=re.M)[1:]:
    title=blk.split('\n')[0]; question=re.search(r'\*\*Question:\*\* (.*)',blk)[1]; sql=re.search(r'```sql\n(.*?)\n```',blk,re.S)[1]
    d.add_heading(title,2); d.add_paragraph(question); code(d,sql); bullets(d,[x[2:].replace('`','') for x in blk.split('**How it works**')[1].strip().split('\n')])
d.add_heading('8. Analysis methodology',1); bullets(d,['Profile the raw export and log each problem.','Clean by written rules and reconcile row counts.','Load the same cleaned files into Excel and MySQL.','Compare Excel totals with SQL results (17 checks).','Rank months, products, people, departments and expenses, then state evidence, action, owner and measure.'],'List Number')
d.add_heading('9. Findings',1); table(d,[['Area','Finding']]+[list(f) for f in FIND],[4.5,12.5])
d.add_heading('10. Business recommendations',1)
for h,ev,ac,owner,kpi in RECS: d.add_heading(h,2); d.add_paragraph(f'{ev} {ac} Owner: {owner}. Measure: {kpi}.')
d.add_heading('11. Conclusion',1); d.add_paragraph(f"The system produces consistent reports from one dataset. For FY 2025-26 it shows sales at {pc(T['ach'])} of target and a net margin of {pc(T['nm'])}, with the clearest opportunities in discount control, product mix and the sales teams below target.")
d.add_heading('Limitations',2); bullets(d,LIMITS)
d.save(ROOT/'07_Documentation'/'Project_Documentation.docx')
print('Created the recommendations report and project documentation')
