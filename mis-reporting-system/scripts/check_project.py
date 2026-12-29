"""One-command health check. It only READS the project; nothing is changed.
Run from the project folder:  python scripts/check_project.py"""
import csv, sys, zipfile
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit('openpyxl is missing. Run:  python -m pip install -r scripts/requirements.txt')

results = []
def check(name, test):
    try:
        ok, note = bool(test()), ''
    except Exception as e:
        ok, note = False, f' ({type(e).__name__}: {e})'
    results.append(ok)
    print('PASS' if ok else 'FAIL', '-', name + note)

def read(folder, name):
    with open(ROOT / '01_Data' / folder / f'{name}.csv', encoding='utf-8') as f:
        return list(csv.DictReader(f))
def revenue():
    return sum(int(r['quantity']) * int(r['unit_price']) * (100 - int(r['discount_pct'])) // 100
               for r in read('Cleaned', 'sales'))
def linked(column, table):
    keys = {r[column] for r in read('Cleaned', table)}
    return all(r[column] in keys for r in read('Cleaned', 'sales'))

check('Raw data has 1,245 rows', lambda: len(read('Original', 'sales_raw')) == 1245)
check('Cleaned data has 1,200 unique sales', lambda: len({r['transaction_id'] for r in read('Cleaned', 'sales')}) == 1200 == len(read('Cleaned', 'sales')))
for column, table in [('employee_id', 'employees'), ('product_id', 'products'), ('region_id', 'regions')]:
    check(f'Every sale links to a record in {table}', lambda: linked(column, table))

def workbook():
    return load_workbook(ROOT / '02_Excel' / 'NovaTech_MIS_Workbook.xlsx', data_only=True, read_only=True)
def total_matches():
    value = workbook()['Monthly_Sales']['D17'].value
    if value is None:
        raise ValueError('no calculated values: open the workbook in Excel and save it')
    return round(value) == revenue()
def no_errors():
    bad = ('#REF!', '#VALUE!', '#DIV/0!', '#NAME?', '#N/A', '#NUM!')
    return not any(v in bad for ws in workbook() for row in ws.iter_rows(values_only=True) for v in row if isinstance(v, str))
check('Excel total revenue matches the cleaned data', total_matches)
check('Excel workbook has no formula error values', no_errors)

def sql_total():
    path = next((ROOT / '03_SQL' / 'query_outputs').glob('Q02_*.csv'))
    with open(path, encoding='utf-8') as f:
        return sum(int(r['revenue']) for r in csv.DictReader(f)) == revenue()
check('Saved MySQL results match the cleaned data', sql_total)
for f in ['01_create_database.sql', '02_insert_data.sql', '04_reporting_queries.sql']:
    check(f'SQL file present: {f}', lambda: (ROOT / '03_SQL' / f).stat().st_size > 0)

def package(path, part):
    with zipfile.ZipFile(path) as z:
        return z.testzip() is None and part in z.namelist()
check('12 monthly PDF reports are complete', lambda: sum(p.read_bytes()[:4] == b'%PDF' for p in (ROOT / '04_Monthly_MIS_Reports').glob('*.pdf')) == 12)
check('Recommendations report is readable', lambda: package(ROOT / '05_Business_Analysis' / 'Business_Recommendations_Report.docx', 'word/document.xml'))
check('Project documentation is readable', lambda: package(ROOT / '07_Documentation' / 'Project_Documentation.docx', 'word/document.xml'))
check('Presentation has slide 12', lambda: package(ROOT / '06_Presentation' / 'NovaTech_Management_Report.pptx', 'ppt/slides/slide12.xml'))

print(f'\n{sum(results)} of {len(results)} checks passed')
sys.exit(0 if all(results) else 1)
