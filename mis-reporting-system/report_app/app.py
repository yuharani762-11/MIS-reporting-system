"""MIS Report App. Run:  python app.py   then use the page that opens in your browser."""
import datetime as dt, io, secrets, sys, threading, webbrowser
from flask import Flask, render_template, request, send_file, abort, redirect, url_for
import mis_core as core

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 30 * 1024 * 1024
app.config['TRUSTED_HOSTS'] = ['127.0.0.1', 'localhost']
TOKEN = secrets.token_hex(16)          # stops other web pages from sending forms to this app
STATE = {}                             # this app serves one person on one computer

@app.before_request
def protect():
    if request.method == 'POST' and request.form.get('token') != TOKEN: abort(403)

def page(**kw):
    R = STATE.get('result')
    extra = {}
    if R:
        peak = max(m['revenue'] for m in R['monthly']) or 1
        extra = dict(R=R, summary=core.summary(R), months=[(m, core.inr(m['revenue']), round(m['revenue'] / peak * 100, 1)) for m in R['monthly']])
    return render_template('index.html', token=TOKEN, fields=core.FIELDS, tables=STATE.get('tables'),
                           mapping=STATE.get('mapping', {}), dates=STATE.get('dates', ('', '')), **extra, **kw)

def take(found, dates=('', '')):
    tables = core.sort_tables(found)
    STATE.clear(); STATE.update(tables=tables, mapping=core.guess(tables['sales']['head']), dates=dates)

@app.get('/')
def home(): return page()

@app.post('/upload')
def upload():
    try:
        files = [f for f in request.files.getlist('files') if f.filename]
        if not files: raise ValueError('Choose at least one file first.')
        take([t for f in files for t in core.read_file(f.filename, f.read())])
    except Exception as e: return page(error=f'Could not read the files. {e}')
    return redirect(url_for('home', _anchor='columns'))

@app.post('/sample')
def sample():
    from pathlib import Path
    folder = Path(__file__).parent / 'sample_data'
    take([t for f in sorted(folder.glob('*.csv')) for t in core.read_file(f.name, f.read_bytes())], ('2025-04-01', '2026-03-31'))
    return redirect(url_for('home', _anchor='columns'))

@app.post('/clean')
def clean():
    if 'tables' not in STATE: return page(error='Upload your files first.')
    STATE['mapping'] = {k: request.form.get(k, '') for k, *_ in core.FIELDS}
    STATE['dates'] = (request.form.get('from', ''), request.form.get('to', ''))
    STATE.pop('result', None)
    try:
        start, end = [dt.date.fromisoformat(d) if d else None for d in STATE['dates']]
        STATE['result'] = core.clean(STATE['tables'], STATE['mapping'], start, end)
    except Exception as e: return page(error=str(e))
    return redirect(url_for('home', _anchor='results'))

FILES = {'excel': (core.make_excel, 'MIS_Report.xlsx'), 'sql': (core.make_sql, 'MIS_Report.sql'),
         'ppt': (core.make_ppt, 'MIS_Report.pptx'), 'csv': (core.make_csv, 'Clean_Data.csv')}

@app.get('/download/<kind>')
def download(kind):
    if kind not in FILES or 'result' not in STATE: return redirect(url_for('home'))
    make, name = FILES[kind]
    return send_file(io.BytesIO(make(STATE['result'])), as_attachment=True, download_name=name)

@app.post('/mysql')
def to_mysql():
    if 'result' not in STATE: return page(error='Clean your data first.')
    f = request.form
    try:
        count, total = core.load_mysql(STATE['result'], f.get('host') or '127.0.0.1', int(f.get('port') or 3306), f.get('user', ''),
                                       f.get('password', ''), f.get('database') or 'mis_report', f.get('replace') == 'yes')
    except Exception as e: return page(db_error=f'MySQL: {e}')
    return page(db_ok=f"Loaded {count:,} sales into database {f.get('database') or 'mis_report'}. Revenue in MySQL: {core.inr(float(total))}.")

if __name__ == '__main__':
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 5000
    threading.Timer(1.2, lambda: webbrowser.open(f'http://127.0.0.1:{port}')).start()
    print(f'MIS Report App is running at http://127.0.0.1:{port}  (close this window to stop it)')
    app.run(host='127.0.0.1', port=port)
