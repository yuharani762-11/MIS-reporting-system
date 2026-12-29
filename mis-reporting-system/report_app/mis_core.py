"""All the data work: read files, clean them, and build Excel, SQL, PowerPoint and CSV."""
import csv, io, re, datetime as dt
from collections import OrderedDict
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import FormulaRule
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

FIELDS = [  # key, label, header names that match, required
    ('id', 'Invoice / transaction ID', ['transaction_id', 'invoice_no', 'invoice_id', 'order_id', 'bill_no', 'id'], False),
    ('date', 'Date', ['transaction_date', 'date', 'order_date', 'invoice_date', 'sale_date'], True),
    ('emp', 'Employee', ['employee_id', 'employee', 'salesperson', 'employee_name', 'sales_person'], False),
    ('prod', 'Product', ['product_id', 'product', 'product_name', 'item'], False),
    ('reg', 'Region', ['region_id', 'region', 'region_name', 'zone'], False),
    ('cust', 'Customer type', ['customer_type', 'segment', 'customer'], False),
    ('qty', 'Quantity', ['quantity', 'qty', 'units'], True),
    ('price', 'Unit price', ['unit_price', 'price', 'rate'], True),
    ('disc', 'Discount %', ['discount_pct', 'discount', 'discount_percent'], False),
    ('pay', 'Payment mode', ['payment_mode', 'payment', 'payment_method'], False)]
CONTROL = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')

def norm(h): return re.sub(r'[^a-z0-9]+', '_', str(h).strip().lower()).strip('_')
def text(v):
    if v is None: return ''
    if isinstance(v, (dt.datetime, dt.date)): return v.strftime('%Y-%m-%d')
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return CONTROL.sub('', str(v)).strip()

def table(rows):
    rows = [r for r in rows if any(text(v) for v in r)]
    if not rows: return None
    head = [norm(text(h)) for h in rows[0]]
    data = []
    for n, r in enumerate(rows[1:], 2):
        rec = {h: text(r[i]) if i < len(r) else '' for i, h in enumerate(head)}
        rec['_row'] = n; data.append(rec)
    return {'head': head, 'data': data}

def read_file(name, blob):
    if name.lower().endswith('.xlsx'):
        wb = load_workbook(io.BytesIO(blob), data_only=True, read_only=True)
        return [t for ws in wb for t in [table(list(ws.iter_rows(values_only=True)))] if t]
    if name.lower().endswith('.csv'):
        try: s = blob.decode('utf-8-sig')
        except UnicodeDecodeError: s = blob.decode('cp1252', errors='replace')   # Excel on Windows
        t = table(list(csv.reader(io.StringIO(s))))
        return [t] if t else []
    raise ValueError(f'{name}: please upload .csv or .xlsx files')

def kind(t):
    h = set(t['head'])
    if 'target_amount' in h: return 'targets'
    if 'amount' in h and h & {'expense_date', 'category'}: return 'expenses'
    if {'employee_id', 'employee_name'} <= h and 'quantity' not in h: return 'employees'
    if 'product_name' in h and not h & {'quantity', 'qty'}: return 'products'
    if 'region_name' in h and not h & {'quantity', 'qty'}: return 'regions'
    return 'sales'

def sort_tables(found):
    out = {}
    score = lambda t: sum(any(n in t['head'] for n in f[2]) for f in FIELDS)
    for t in found:
        k = kind(t)
        if k != 'sales' or k not in out or score(t) > score(out[k]): out[k] = t
    if 'sales' not in out: raise ValueError('No sales data found. Include a file with date, quantity and price columns.')
    return out

def guess(head): return {k: next((n for n in names if n in head), '') for k, _, names, _ in FIELDS}

MONTHS = {m: i for i, m in enumerate('jan feb mar apr may jun jul aug sep oct nov dec'.split(), 1)}
def parse_date(s):
    s = str(s).strip()
    for pat, order in [(r'(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ].*)?', 'ymd'), (r'(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})', 'dmy'),
                       (r'(\d{1,2})[ /-]([A-Za-z]{3})[A-Za-z]*[ /-](\d{4})', 'dmy')]:
        m = re.fullmatch(pat, s)
        if m:
            p = dict(zip(order, m.groups()))
            try:
                mo = MONTHS[p['m'].lower()] if p['m'].isalpha() else int(p['m'])
                return dt.date(int(p['y']), mo, int(p['d']))
            except (ValueError, KeyError): return None
    return None

def num(s):
    t = re.sub(r'[,₹$%\s]', '', str(s))
    if t == '': return None
    try: v = float(t)
    except ValueError: return float('nan')
    return v if abs(v) < 1e12 else float('nan')

def clean(tables, mapping, date_from=None, date_to=None):
    missing = [label for k, label, _, req in FIELDS if req and not mapping.get(k)]
    if missing: raise ValueError('Choose the column for: ' + ', '.join(missing))
    def index(name, key): return {r.get(key, '').upper(): r for r in tables.get(name, {}).get('data', [])}
    emps, prods, regs = index('employees', 'employee_id'), index('products', 'product_id'), index('regions', 'region_id')
    seen, rows, log = set(), [], []
    for r in tables['sales']['data']:
        g = lambda k: r.get(mapping.get(k) or '', '') if mapping.get(k) else ''
        tid = g('id')[:180]
        def note(issue, action): log.append((r['_row'], tid, issue, action))
        key = tid.upper() if tid else tuple(r[h].lower() for h in tables['sales']['head'])
        if key in seen: note('Duplicate record', 'Removed'); continue
        seen.add(key)
        date = parse_date(g('date'))
        if not date: note('Date missing or not understood', 'Rejected'); continue
        if (date_from and date < date_from) or (date_to and date > date_to): note('Date outside chosen period', 'Rejected'); continue
        emp, prod, reg = g('emp'), g('prod'), g('reg')
        if emps:
            emp = emp.upper()
            if emp not in emps: note('Employee not in employee file', 'Rejected'); continue
        qty = num(g('qty'))
        if qty is None or not qty > 0: note('Quantity missing, zero or not a number', 'Rejected'); continue
        p = prods.get(prod.upper())
        if prods and prod and not p: note('Product not in product file', 'Rejected'); continue
        if p: prod = prod.upper()
        price = num(g('price'))
        if price is None and p: price = num(p.get('unit_price', '')); note('Price missing', 'Filled from product file')
        if price is None or not price >= 0: note('Price missing or not a number', 'Rejected'); continue
        disc = num(g('disc'))
        if disc is None:
            disc = 0.0
            if mapping.get('disc'): note('Discount missing', 'Set to 0')
        if not 0 <= disc <= 100: note('Discount not between 0 and 100', 'Rejected'); continue
        if not reg and emps.get(emp, {}).get('region_id'): reg = emps[emp]['region_id']; note('Region missing', 'Filled from employee file')
        fix = lambda v: ' '.join(v.split())[:180] or 'Not Specified'
        title = lambda v: v.capitalize() if v.isupper() and len(v) > 3 else v
        cost = num(p.get('unit_cost', '')) if p else None
        rows.append(dict(id=tid.upper() if tid else f"ROW{r['_row']}", date=date, month=date.strftime('%Y-%m'), emp=fix(emp), prod=fix(prod),
            cust=title(fix(g('cust'))), qty=qty, price=price, disc=disc, pay=fix(g('pay')), revenue=round(qty * price * (100 - disc) / 100 + 1e-9, 2),
            cost=None if cost is None or cost != cost else round(cost * qty, 2),
            emp_name=fix(emps.get(emp, {}).get('employee_name') or emp), prod_name=fix((p or {}).get('product_name') or prod),
            region=fix(regs.get(reg.upper(), {}).get('region_name') or reg)))
    if not rows: raise ValueError('No valid rows were left. Check the column choices and dates.')
    rows.sort(key=lambda x: (x['date'], x['id']))
    months = sorted({x['month'] for x in rows})
    targets, expenses, tmap, emap, skipped = [], [], {}, {}, 0
    for t in tables.get('targets', {}).get('data', []):
        d, v = parse_date(t.get('month_start') or t.get('month') or t.get('date', '')), num(t.get('target_amount', ''))
        if d and v is not None and v >= 0:
            m = d.strftime('%Y-%m'); targets.append((d.replace(day=1), t.get('employee_id', '').upper()[:180], v)); tmap[m] = tmap.get(m, 0) + v
        else: skipped += 1
    for e in tables.get('expenses', {}).get('data', []):
        d, v = parse_date(e.get('expense_date') or e.get('date', '')), num(e.get('amount', ''))
        if d and v is not None and v == v:
            m = d.strftime('%Y-%m'); expenses.append((d, (e.get('category') or 'Other')[:180], v)); emap[m] = emap.get(m, 0) + v
        else: skipped += 1
    def by(key):
        groups = OrderedDict()
        for x in rows:
            g = groups.setdefault(x[key], {'name': x[key], 'count': 0, 'qty': 0, 'revenue': 0})
            g['count'] += 1; g['qty'] += x['qty']; g['revenue'] += x['revenue']
        return sorted(groups.values(), key=lambda g: -g['revenue'])
    has_cost = bool(prods) and all(x['cost'] is not None for x in rows)
    monthly = []
    for m in months:
        a = [x for x in rows if x['month'] == m]
        monthly.append(dict(month=m, count=len(a), qty=sum(x['qty'] for x in a), revenue=round(sum(x['revenue'] for x in a), 2),
            cost=round(sum(x['cost'] for x in a), 2) if has_cost else None, target=tmap.get(m), expense=emap.get(m, 0)))
    return dict(rows=rows, log=log, months=months, monthly=monthly, products=by('prod_name'), employees=by('emp_name'), regions=by('region'),
        targets=targets, expenses=expenses, raw=len(tables['sales']['data']), dups=sum(l[3] == 'Removed' for l in log),
        rejected=sum(l[3] == 'Rejected' for l in log), skipped=skipped, total=round(sum(x['revenue'] for x in rows), 2),
        units=sum(x['qty'] for x in rows), has_tgt=any(m in tmap for m in months), has_profit=has_cost and bool(expenses))

def inr(v):
    s = str(abs(int(round(v))))
    if len(s) > 3:
        head, tail, parts = s[:-3], s[-3:], []
        while len(head) > 2: parts.insert(0, head[-2:]); head = head[:-2]
        s = ','.join([head] + parts + [tail])
    return ('-' if v < 0 else '') + '₹' + s

def summary(R):
    out = [('Rows uploaded', R['raw']), ('Duplicates removed', R['dups']), ('Invalid rows removed', R['rejected']), ('Clean rows', len(R['rows'])),
           ('Total revenue', inr(R['total'])), ('Quantity sold', f"{R['units']:,.0f}"), ('Top product', R['products'][0]['name']), ('Top employee', R['employees'][0]['name'])]
    if R['has_tgt']:
        with_t = [m for m in R['monthly'] if m['target'] is not None]
        t = sum(m['target'] for m in with_t)
        if t: out.append(('Target achievement', f"{sum(m['revenue'] for m in with_t) / t * 100:.1f}%"))
    if R['has_profit']: out.append(('Net profit (before tax)', inr(sum(m['revenue'] - m['cost'] - m['expense'] for m in R['monthly']))))
    if R['skipped']: out.append(('Target/expense rows skipped', R['skipped']))
    return out

COLS = [('Transaction_ID', 'id'), ('Date', 'date'), ('Employee', 'emp'), ('Employee_Name', 'emp_name'), ('Product', 'prod'), ('Product_Name', 'prod_name'),
        ('Region', 'region'), ('Customer_Type', 'cust'), ('Quantity', 'qty'), ('Unit_Price', 'price'), ('Discount_Pct', 'disc'), ('Payment_Mode', 'pay'),
        ('Revenue', 'revenue'), ('Cost', 'cost'), ('Month', 'month')]

def make_csv(R):
    buf = io.StringIO(); w = csv.writer(buf); w.writerow([c[0] for c in COLS])
    for r in R['rows']:   # a leading ' stops spreadsheet apps running uploaded text as a formula
        w.writerow(["'" + v if isinstance(v, str) and v[:1] in '=+-@' else v for v in (r[k] for _, k in COLS)])
    return buf.getvalue().encode('utf-8-sig')

def make_excel(R):
    wb = Workbook(); wb.remove(wb.active)
    def sheet(name, head, width=18):
        ws = wb.create_sheet(name); ws.append(head); ws.freeze_panes = 'A2'
        for i, c in enumerate(ws[1]):
            c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1D3B8B'); ws.column_dimensions[c.column_letter].width = width
        return ws
    def add(ws, values, formulas=()):
        ws.append(values)
        for i, c in enumerate(ws[ws.max_row]):
            if isinstance(c.value, str) and c.value.startswith('=') and i not in formulas: c.data_type = 's'
    def fmt(ws, cols, f):
        for col in cols:
            for c in ws[col][1:]: c.number_format = f
    S = sheet('Summary', ['Result', 'Value'], 36)
    for p in summary(R): add(S, list(p))
    D = sheet('Cleaned_Data', [c[0] for c in COLS]); N = len(R['rows']) + 1
    for n, r in enumerate(R['rows'], 2):
        v = [r[k] for _, k in COLS]; v[12] = f'=ROUND(I{n}*J{n}*(100-K{n})/100,2)'; add(D, v, formulas=(12,))
    fmt(D, 'B', 'dd-mmm-yyyy'); fmt(D, 'JMN', '₹#,##0'); D.auto_filter.ref = f'A1:O{N}'
    rng = lambda c: f'Cleaned_Data!${c}$2:${c}${N}'
    for name, label, data, col in [('Monthly_Sales', 'Month', [dict(m, name=m['month']) for m in R['monthly']], 'O'), ('Product_Sales', 'Product', R['products'], 'F'),
                                   ('Region_Sales', 'Region', R['regions'], 'G'), ('Employee_Sales', 'Employee', R['employees'], 'D')]:
        ws = sheet(name, [label, 'Transactions', 'Quantity', 'Revenue', 'Share %'], 24); last = len(data) + 1
        for n, x in enumerate(data, 2):
            add(ws, [x['name'], f'=SUMPRODUCT(--({rng(col)}=A{n}))', f"=SUMPRODUCT(({rng(col)}=A{n})*{rng('I')})",
                     f"=SUMPRODUCT(({rng(col)}=A{n})*{rng('M')})", f'=IFERROR(D{n}/SUM($D$2:$D${last}),0)'], formulas=(1, 2, 3, 4))
        fmt(ws, 'D', '₹#,##0'); fmt(ws, 'E', '0.0%')
    k = len(R['months']) + 1
    if R['has_tgt']:
        ws = sheet('Target_vs_Actual', ['Month', 'Target', 'Actual', 'Achievement %', 'Gap', 'Status'])
        for n, m in enumerate(R['monthly'], 2):
            add(ws, [m['month'], m['target'], f'=INDEX(Monthly_Sales!$D$2:$D${k},MATCH(A{n},Monthly_Sales!$A$2:$A${k},0))', f'=IFERROR(C{n}/B{n},0)', f'=C{n}-N(B{n})',
                     f'=IF(N(B{n})=0,"No target",IF(D{n}>=1,"Achieved",IF(D{n}>=0.9,"Near Target","Below Target")))'], formulas=(2, 3, 4, 5))
        fmt(ws, 'BCE', '₹#,##0'); fmt(ws, 'D', '0.0%')
        for word, color in [('Achieved', 'C6EFCE'), ('Near Target', 'FFEB9C'), ('Below Target', 'FFC7CE')]:
            ws.conditional_formatting.add(f'F2:F{k}', FormulaRule(formula=[f'F2="{word}"'], fill=PatternFill('solid', bgColor=color)))
    if R['has_profit']:
        ws = sheet('Profit_and_Loss', ['Month', 'Revenue', 'Cost of Goods', 'Gross Profit', 'Expenses', 'Net Profit', 'Net Margin %'])
        for n, m in enumerate(R['monthly'], 2):
            add(ws, [m['month'], f"=SUMPRODUCT(({rng('O')}=A{n})*{rng('M')})", f"=SUMPRODUCT(({rng('O')}=A{n})*{rng('N')})", f'=B{n}-C{n}', m['expense'],
                     f'=D{n}-E{n}', f'=IFERROR(F{n}/B{n},0)'], formulas=(1, 2, 3, 5, 6))
        fmt(ws, 'BCDEF', '₹#,##0'); fmt(ws, 'G', '0.0%')
    L = sheet('Cleaning_Log', ['File Row', 'ID', 'Issue', 'Action'], 30)
    for row in R['log']: add(L, list(row))
    out = io.BytesIO(); wb.save(out); return out.getvalue()

SALES_COLS = ['transaction_id', 'sale_date', 'employee', 'employee_name', 'product', 'product_name', 'region', 'customer_type', 'quantity', 'unit_price', 'discount_pct', 'payment_mode', 'revenue', 'cost']
SCHEMA = {
    'sales': 'CREATE TABLE sales (transaction_id VARCHAR(190) PRIMARY KEY, sale_date DATE NOT NULL, employee VARCHAR(190), employee_name VARCHAR(190), product VARCHAR(190), product_name VARCHAR(190), region VARCHAR(190), customer_type VARCHAR(190), quantity DECIMAL(16,2), unit_price DECIMAL(16,2), discount_pct DECIMAL(5,2), payment_mode VARCHAR(190), revenue DECIMAL(20,2), cost DECIMAL(20,2))',
    'targets': 'CREATE TABLE targets (month_start DATE, employee VARCHAR(190), target_amount DECIMAL(20,2))',
    'expenses': 'CREATE TABLE expenses (expense_date DATE, category VARCHAR(190), amount DECIMAL(20,2))'}

def sql_data(R):
    sales = [(r['id'], r['date'], r['emp'], r['emp_name'], r['prod'], r['prod_name'], r['region'], r['cust'], r['qty'], r['price'], r['disc'], r['pay'], r['revenue'], r['cost']) for r in R['rows']]
    out = [('sales', SALES_COLS, sales)]
    if R['targets']: out.append(('targets', ['month_start', 'employee', 'target_amount'], R['targets']))
    if R['expenses']: out.append(('expenses', ['expense_date', 'category', 'amount'], R['expenses']))
    return out

def make_sql(R):
    def q(v):
        if v is None: return 'NULL'
        if isinstance(v, (int, float)): return repr(round(v, 2))
        return "'" + str(v).replace('\\', '\\\\').replace("'", "''") + "'"
    out = ['-- WARNING: running this again deletes and rebuilds the mis_report database.', 'DROP DATABASE IF EXISTS mis_report;',
           'CREATE DATABASE mis_report CHARACTER SET utf8mb4;', 'USE mis_report;']
    for name, cols, data in sql_data(R):
        out.append(SCHEMA[name] + ';')
        for i in range(0, len(data), 200):
            out.append(f"INSERT INTO {name} ({', '.join(cols)}) VALUES\n" + ',\n'.join('(' + ', '.join(map(q, row)) + ')' for row in data[i:i + 200]) + ';')
    out += ['\n-- Monthly revenue', "SELECT DATE_FORMAT(sale_date,'%Y-%m') AS month, SUM(revenue) AS revenue FROM sales GROUP BY month ORDER BY month;",
            '-- Daily sales', 'SELECT sale_date, COUNT(*) AS transactions, SUM(revenue) AS revenue FROM sales GROUP BY sale_date ORDER BY sale_date;']
    for label, col in [('Product', 'product_name'), ('Region', 'region'), ('Employee', 'employee_name')]:
        out += [f'-- {label}-wise sales', f'SELECT {col}, SUM(revenue) AS revenue FROM sales GROUP BY {col} ORDER BY revenue DESC;']
    return ('\n'.join(out) + '\n').encode('utf-8')

def load_mysql(R, host, port, user, password, database, replace):
    """Loads the clean data into MySQL. It only ever removes its own three tables."""
    import mysql.connector
    if not re.fullmatch(r'[A-Za-z0-9_]{1,60}', database): raise ValueError('Database name: use only letters, numbers and _.')
    if database.lower() in ('mysql', 'sys', 'information_schema', 'performance_schema'): raise ValueError('That is a MySQL system database. Choose another name.')
    con = mysql.connector.connect(host=host, port=port, user=user, password=password, connection_timeout=8)
    try:
        cur = con.cursor()
        cur.execute('SELECT table_name FROM information_schema.tables WHERE table_schema=%s', (database,))
        existing = {t[0].lower() for t in cur.fetchall()}
        if existing - set(SCHEMA): raise ValueError(f'"{database}" already holds other tables. Choose a new database name.')
        if existing and not replace: raise ValueError(f'"{database}" already has data. Tick "Replace old data" or choose a new name.')
        cur.execute(f'CREATE DATABASE IF NOT EXISTS `{database}` CHARACTER SET utf8mb4'); cur.execute(f'USE `{database}`')
        for name in existing: cur.execute(f'DROP TABLE `{name}`')
        for name, cols, data in sql_data(R):
            cur.execute(SCHEMA[name])
            cur.executemany(f"INSERT INTO {name} ({', '.join(cols)}) VALUES ({', '.join(['%s'] * len(cols))})", data)
        con.commit()
        cur.execute('SELECT COUNT(*), SUM(revenue) FROM sales')
        return cur.fetchone()
    finally: con.close()

def make_ppt(R):
    p = Presentation(); p.slide_width, p.slide_height = Inches(13.333), Inches(7.5)
    ink = RGBColor(0x1D, 0x3B, 0x8B)
    def slide(title):
        s = p.slides.add_slide(p.slide_layouts[5]); t = s.shapes.title
        t.left, t.top, t.width, t.height = Inches(.6), Inches(.3), Inches(12), Inches(.9); t.text = title
        t.text_frame.paragraphs[0].font.size = Pt(30); t.text_frame.paragraphs[0].font.color.rgb = ink
        return s
    def grid(s, rows, widths):
        t = s.shapes.add_table(len(rows), len(rows[0]), Inches(.6), Inches(1.4), Inches(sum(widths)), Inches(.38 * len(rows))).table
        for j, w in enumerate(widths): t.columns[j].width = Inches(w)
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                t.cell(i, j).text = str(v); t.cell(i, j).text_frame.paragraphs[0].font.size = Pt(14)
    def chart(s, kind_, names, values):
        d = CategoryChartData(); d.categories = names; d.add_series('Revenue', values)
        c = s.shapes.add_chart(kind_, Inches(.5), Inches(1.4), Inches(12.3), Inches(5.8), d).chart
        c.has_legend = False; c.has_title = False; c.font.size = Pt(12); c.value_axis.tick_labels.number_format = '#,##0'; c.value_axis.tick_labels.number_format_is_linked = False
        f = c.plots[0].series[0].format.fill; f.solid(); f.fore_color.rgb = ink
    s = slide('MIS management report')
    box = s.shapes.add_textbox(Inches(.6), Inches(2), Inches(12), Inches(1)).text_frame
    box.text = f"Sales from {R['rows'][0]['date']:%d %b %Y} to {R['rows'][-1]['date']:%d %b %Y}"; box.paragraphs[0].font.size = Pt(22)
    grid(slide('Summary'), [('Measure', 'Value')] + summary(R), [6, 6])
    chart(slide('Monthly revenue (₹)'), XL_CHART_TYPE.COLUMN_CLUSTERED, R['months'], [m['revenue'] for m in R['monthly']])
    top = R['products'][:10][::-1]
    chart(slide('Top products by revenue (₹)'), XL_CHART_TYPE.BAR_CLUSTERED, [x['name'] for x in top], [x['revenue'] for x in top])
    for title_, key, label in [('Top employees', 'employees', 'Employee'), ('Region-wise sales', 'regions', 'Region')]:
        grid(slide(title_), [(label, 'Transactions', 'Revenue')] + [(x['name'], x['count'], inr(x['revenue'])) for x in R[key][:10]], [6, 3, 3])
    out = io.BytesIO(); p.save(out); return out.getvalue()
