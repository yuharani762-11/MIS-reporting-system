"""Creates the SIMULATED NovaTech Solutions dataset (FY 2025-26). Fixed seed = same data every run."""
import random, datetime as dt, csv, os
from pathlib import Path
random.seed(2026)
ROOT = Path(__file__).resolve().parents[1]; OUT = ROOT/'01_Data'/'Original'; OUT.mkdir(parents=True, exist_ok=True)

def write(name, header, rows):
    with open(OUT/f'{name}.csv','w',newline='',encoding='utf-8') as f:
        w=csv.writer(f); w.writerow(header); w.writerows(rows)

departments=[('D01','Enterprise Sales','Sales','Rajesh Iyer'),('D02','Retail Sales','Sales','Sneha Kulkarni'),
 ('D03','Channel Sales','Sales','Amit Verma'),('D04','Online Sales','Sales','Priya Nair'),
 ('D05','Marketing','Support','Karan Malhotra'),('D06','Operations','Support','Deepa Menon'),
 ('D07','Finance','Support','Suresh Gupta'),('D08','Human Resources','Support','Anita Rao')]
regions=[('R01','North','Delhi'),('R02','South','Bengaluru'),('R03','East','Kolkata'),('R04','West','Mumbai'),('R05','Central','Bhopal')]

# (name, gender, dept, designation, region, salary)
E=[('Rajesh Iyer','M','D01','Sales Manager','R02',115000),('Vikram Singh','M','D01','Senior Sales Executive','R01',72000),
('Meera Pillai','F','D01','Senior Sales Executive','R04',70000),('Arjun Das','M','D01','Sales Executive','R03',48000),
('Neha Sharma','F','D01','Sales Executive','R01',46000),('Rohit Jain','M','D01','Sales Executive','R05',44000),
('Sneha Kulkarni','F','D02','Sales Manager','R04',105000),('Imran Khan','M','D02','Senior Sales Executive','R01',62000),
('Pooja Reddy','F','D02','Sales Executive','R02',42000),('Sanjay Yadav','M','D02','Sales Executive','R05',38000),
('Ritika Sen','F','D02','Sales Executive','R03',39000),('Manish Patel','M','D02','Sales Executive','R04',41000),
('Amit Verma','M','D03','Sales Manager','R01',100000),('Divya Krishnan','F','D03','Senior Sales Executive','R02',64000),
('Harsh Mehta','M','D03','Sales Executive','R04',43000),('Farhan Ali','M','D03','Sales Executive','R03',40000),
('Kavya Shetty','F','D03','Sales Executive','R02',41000),('Priya Nair','F','D04','Sales Manager','R02',98000),
('Nitin Chauhan','M','D04','Senior Sales Executive','R01',58000),('Ayesha Shaikh','F','D04','Sales Executive','R04',38000),
('Tarun Bose','M','D04','Sales Executive','R03',36000),('Shreya Joshi','F','D04','Sales Executive','R05',37000),
('Karan Malhotra','M','D05','Marketing Manager','R01',95000),('Isha Kapoor','F','D05','Marketing Executive','R04',45000),
('Deepa Menon','F','D06','Operations Manager','R02',92000),('Vivek Tiwari','M','D06','MIS Executive','R02',38000),
('Suresh Gupta','M','D07','Finance Manager','R04',110000),('Nandini Ghosh','F','D07','Accounts Executive','R04',42000),
('Anita Rao','F','D08','HR Manager','R02',90000),('Gaurav Mishra','M','D08','HR Executive','R02',36000)]
employees=[]
for i,(n,g,d,des,r,s) in enumerate(E,1):
    j=dt.date(2017,1,1)+dt.timedelta(days=random.randint(0,2800))
    employees.append((f'E{i:03d}',n,g,d,des,r,j.isoformat(),s,'Active'))

# id, name, category, price, cost, popularity, qty range
P=[('P001','NovaBook Business Laptop','Hardware',56000,42800,16,(1,5)),
('P002','NovaStation Desktop','Hardware',48000,37600,10,(1,4)),
('P003','NovaServe Rack Server','Hardware',245000,189500,4,(1,2)),
('P004','24-Port Network Switch','Networking',18500,13000,10,(1,6)),
('P005','NovaGuard Firewall','Networking',85000,57800,6,(1,3)),
('P006','Laser Printer Pro','Peripherals',22000,17200,9,(1,5)),
('P007','Online UPS 2KVA','Peripherals',14500,10900,8,(1,6)),
('P008','Office Suite Licence','Software',9500,5200,11,(3,15)),
('P009','Endpoint Security Pack','Software',3200,1500,9,(5,30)),
('P010','NovaERP Licence','Software',150000,60000,4,(1,2)),
('P011','Cloud Backup Subscription','Services',24000,11500,7,(1,4)),
('P012','Annual Maintenance Contract','Services',45000,24700,6,(1,3))]
products=[p[:5] for p in P]

months=[dt.date(2025,m,1) for m in range(4,13)]+[dt.date(2026,m,1) for m in range(1,4)]
season=dict(zip(months,[.82,.86,.96,.90,1.00,1.12,1.22,1.08,1.00,.88,.95,1.36]))
sales_emps=[e for e in employees if e[3] in ('D01','D02','D03','D04')]
# hidden selling strength: how often and how big each person sells
freq={e[0]:random.uniform(.6,1.4) for e in sales_emps}
size={'D01':1.75,'D02':1.00,'D03':1.35,'D04':0.80}

# exactly 1200 valid transactions, spread by season
tot=sum(season.values()); counts={m:int(1200*season[m]/tot) for m in months}
counts[months[-1]]+=1200-sum(counts.values())
def workdays(m):
    d=m; out=[]
    while d.month==m.month:
        if d.weekday()<6: out.append(d)
        d+=dt.timedelta(1)
    return out
sales=[]
for m in months:
    days=workdays(m)
    for _ in range(counts[m]):
        e=random.choices(sales_emps,[freq[x[0]] for x in sales_emps])[0]
        p=random.choices(P,[x[5] for x in P])[0]
        q=random.randint(*p[6]); q=max(1,round(q*size[e[3]]))
        disc=random.choices([0,2,5,8,10],[30,20,28,14,8])[0]
        ctype=random.choices(['Corporate','SME','Government','Education','Individual'],[34,32,12,12,10])[0]
        pay=random.choices(['Bank Transfer','UPI','Credit Card','Cheque'],[48,20,17,15])[0]
        sales.append([None,random.choice(days),e[0],p[0],e[5],ctype,q,p[3],disc,pay])
sales.sort(key=lambda r:r[1])
for i,r in enumerate(sales,1): r[0]=f'T{i:05d}'

# targets: based on role and season, set independently of the actual results
base={('D01','Sales Manager'):850000,('D01','Senior Sales Executive'):1100000,('D01','Sales Executive'):950000,
('D02','Sales Manager'):450000,('D02','Senior Sales Executive'):600000,('D02','Sales Executive'):525000,
('D03','Sales Manager'):600000,('D03','Senior Sales Executive'):800000,('D03','Sales Executive'):700000,
('D04','Sales Manager'):360000,('D04','Senior Sales Executive'):475000,('D04','Sales Executive'):420000}
price={p[0]:p[3] for p in P}
rev=lambda r:r[6]*r[7]*(100-r[8])//100
# one company-wide scale so the annual plan is about 5% above actual (a normal stretch plan)
raw_t={(m,e[0]):base[(e[3],e[4])]*season[m]**0.8 for m in months for e in sales_emps}
scale=sum(map(rev,sales))*1.05/sum(raw_t.values())
targets=[]
for m in months:
    for e in sales_emps:
        t=round(raw_t[(m,e[0])]*scale/10000)*10000
        targets.append((f'TG{len(targets)+1:04d}',m.isoformat(),e[0],t))

expenses=[]
def add(d,dep,cat,desc,amt,mode='Bank Transfer'):
    expenses.append((f'EX{len(expenses)+1:04d}',d.isoformat(),dep,cat,desc,int(round(amt/100)*100),mode))
monthly_rev={m:sum(rev(r) for r in sales if (r[1].year,r[1].month)==(m.year,m.month)) for m in months}
for m in months:
    last=workdays(m)[-1]; u=random.uniform
    for dep,*_ in departments:
        add(last,dep,'Salaries',f'Salaries {m:%b %Y}',sum(e[7] for e in employees if e[3]==dep))
    add(m.replace(day=5),'D06','Office Rent','Office rent - all locations',380000)
    add(m.replace(day=12),'D05','Marketing & Advertising','Digital and event campaigns',u(380000,480000)*(1.6 if m.month in (9,10) else 1.35 if m.month==3 else 1),'Credit Card')
    for dep in ('D01','D02','D03','D04'):
        add(m.replace(day=18),dep,'Travel','Client visits',u(50000,85000)*season[m],'UPI')
    add(m.replace(day=10),'D06','Logistics','Delivery and freight',monthly_rev[m]*u(.020,.027))
    add(m.replace(day=8),'D06','Utilities','Power and internet',u(85000,110000)*(1.25 if m.month in (5,6) else 1))
    add(m.replace(day=15),'D06','IT & Software','Internal software and cloud',u(150000,200000))
    add(m.replace(day=20),'D07','Office Supplies','Stationery and consumables',u(35000,65000),'UPI')
    add(m.replace(day=22),'D08','Training','Employee training',u(30000,90000))
    add(m.replace(day=25),'D07','Miscellaneous','Bank charges and sundry',u(30000,70000),'Cheque')

write('departments',['department_id','department_name','department_type','department_head'],departments)
write('regions',['region_id','region_name','head_office_city'],regions)
write('employees',['employee_id','employee_name','gender','department_id','designation','region_id','joining_date','monthly_salary','status'],employees)
write('products',['product_id','product_name','category','unit_price','unit_cost'],products)
write('targets',['target_id','month_start','employee_id','target_amount'],targets)
write('expenses',['expense_id','expense_date','department_id','category','description','amount','payment_mode'],expenses)

# ---- raw export: deliberately add the data-quality problems found in real extracts ----
raw=[[r[0],r[1].isoformat()]+r[2:] for r in sales]
idx=random.sample(range(1200),163); it=iter(idx)
def take(n): return [next(it) for _ in range(n)]
for i in take(18): raw[i][4]=''                       # missing region
for i in take(15): raw[i][7]=''                       # missing unit price
for i in take(20): raw[i][8]=''                       # missing discount
for i in take(10): raw[i][9]=''                       # missing payment mode
for k,i in enumerate(take(60)):                        # mixed date formats
    d=sales[i][1]; raw[i][1]=d.strftime('%d/%m/%Y') if k%2 else d.strftime('%d-%b-%Y')
for k,i in enumerate(take(40)):                        # spaces / wrong case
    if k%2: raw[i][2]=' '+raw[i][2].lower()+' '
    else: raw[i][5]=raw[i][5].upper()+'  '
bad=[]
for k in range(15):                                    # unrecoverable records
    r=list(raw[random.randrange(1200)]); r[0]=f'T{1201+k:05d}'; r[1]=sales[random.randrange(1200)][1].isoformat()
    if k<6: r[6]=''
    elif k<10: r[6]=random.choice([0,-2,-1])
    elif k<13: r[2]='E099'
    else: r[1]=['2024-11-18','2027-01-09'][k-13]
    bad.append(r)
dups=[list(raw[i]) for i in random.sample(range(1200),30)]
for r in bad+dups: raw.insert(random.randrange(len(raw)+1),r)
write('sales_raw',['transaction_id','transaction_date','employee_id','product_id','region_id','customer_type','quantity','unit_price','discount_pct','payment_mode'],raw)
print('raw rows',len(raw),'revenue',sum(map(rev,sales)),'target',sum(t[3] for t in targets),'opex',sum(e[5] for e in expenses))
