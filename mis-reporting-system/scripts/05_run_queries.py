"""Runs every query in 04_reporting_queries.sql and saves each result as CSV.
Needs a running MySQL with the database already loaded.
If your MySQL has a password:  python scripts/05_run_queries.py -u root -p
The mysql command must be on your PATH."""
import subprocess, re, csv, sys, os, getpass
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]; SQL=ROOT/'03_SQL'
args=sys.argv[1:]; env=dict(os.environ)
if '-p' in args:                      # ask for the password once, not once per query
    args.remove('-p'); env['MYSQL_PWD']=getpass.getpass('MySQL password: ')
text=(SQL/'04_reporting_queries.sql').read_text(encoding='utf-8')
for block in re.split(r'^-- QUERY ',text,flags=re.M)[1:]:
    head,body=block.split('\n',1); n=int(head.split(':')[0]); title=head.split(':',1)[1].strip()
    r=subprocess.run(['mysql',*args,'--default-character-set=utf8mb4','--batch','novatech_mis'],input=body,capture_output=True,encoding='utf-8',env=env)
    if r.returncode: sys.exit(f'Query {n} failed: {r.stderr}')
    with open(SQL/'query_outputs'/f"Q{n:02d}_{re.sub(r'[^A-Za-z]+','_',title).strip('_')}.csv",'w',newline='',encoding='utf-8') as f:
        csv.writer(f).writerows(l.split('\t') for l in r.stdout.splitlines())
    print(n,title,len(r.stdout.splitlines())-1,'rows')
