"""Cleans sales_raw.csv using written rules and logs every action."""
import csv, datetime as dt, shutil
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]; SRC=ROOT/'01_Data'/'Original'; OUT=ROOT/'01_Data'/'Cleaned'; OUT.mkdir(parents=True,exist_ok=True)
read=lambda n:list(csv.DictReader(open(SRC/f'{n}.csv',encoding='utf-8')))
emps={e['employee_id']:e for e in read('employees')}; prods={p['product_id']:p for p in read('products')}
raw=read('sales_raw'); log=[]; clean=[]; seen=set()
CT={c.lower():c for c in ['Corporate','SME','Government','Education','Individual']}
for n,r in enumerate(raw,start=2):                    # start=2 -> Excel row number
    tid=r['transaction_id'].strip()
    def note(issue,action): log.append([n,tid,issue,action])
    if tid in seen: note('Duplicate transaction ID','Removed'); continue
    seen.add(tid)
    emp=r['employee_id'].strip().upper()
    if emp!=r['employee_id']: note('Extra spaces / lower case in employee ID','Trimmed and upper-cased')
    ct=CT[r['customer_type'].strip().lower()]
    if ct!=r['customer_type']: note('Wrong case / spaces in customer type','Standardised')
    s=r['transaction_date'].strip(); d=None
    for f in ('%Y-%m-%d','%d/%m/%Y','%d-%b-%Y'):
        try: d=dt.datetime.strptime(s,f).date(); break
        except ValueError: pass
    if d is None or not dt.date(2025,4,1)<=d<=dt.date(2026,3,31): note('Date outside FY 2025-26','Rejected'); continue
    if s!=d.isoformat(): note('Date stored as text in another format','Converted to real date')
    if emp not in emps: note('Employee ID not in employee master','Rejected'); continue
    q=r['quantity'].strip()
    if q=='': note('Quantity missing','Rejected (cannot be recovered)'); continue
    if int(q)<=0: note('Quantity zero or negative','Rejected'); continue
    reg=r['region_id']
    if not reg: reg=emps[emp]['region_id']; note('Region missing','Filled from employee master')
    price=r['unit_price']
    if not price: price=prods[r['product_id']]['unit_price']; note('Unit price missing','Filled from product master')
    disc=r['discount_pct']
    if disc=='': disc='0'; note('Discount missing','Set to 0%')
    pay=r['payment_mode']
    if not pay: pay='Not Specified'; note('Payment mode missing','Set to Not Specified')
    clean.append([tid,d.isoformat(),emp,r['product_id'],reg,ct,int(q),int(price),int(disc),pay])
clean.sort(key=lambda x:(x[1],x[0]))
def write(n,h,rows):
    with open(OUT/n,'w',newline='',encoding='utf-8') as f: w=csv.writer(f); w.writerow(h); w.writerows(rows)
write('sales.csv',list(raw[0].keys()),clean)
write('cleaning_log.csv',['raw_excel_row','transaction_id','issue_found','action_taken'],log)
for n in ['departments','regions','employees','products','targets','expenses']: shutil.copy(SRC/f'{n}.csv',OUT/f'{n}.csv')
from collections import Counter
print('raw',len(raw),'clean',len(clean)); print(Counter((l[2],l[3]) for l in log))
