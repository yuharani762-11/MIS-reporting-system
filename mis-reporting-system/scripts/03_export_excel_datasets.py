"""Saves the original and cleaned CSVs as formatted Excel files."""
import csv, datetime as dt
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
ROOT=Path(__file__).resolve().parents[1]
def conv(h,v):
    if v=='': return None
    if h in('transaction_date','joining_date','month_start','expense_date'):
        try: return dt.datetime.strptime(v,'%Y-%m-%d')
        except ValueError: return v
    if h in('monthly_salary','unit_price','unit_cost','target_amount','amount','quantity','discount_pct','raw_excel_row'): return int(v)
    return v
for folder,out in [('Original','NovaTech_Original_Data.xlsx'),('Cleaned','NovaTech_Cleaned_Data.xlsx')]:
    wb=Workbook(); wb.remove(wb.active)
    for f in sorted((ROOT/'01_Data'/folder).glob('*.csv')):
        rows=list(csv.reader(open(f,encoding='utf-8'))); ws=wb.create_sheet(f.stem[:31]); h=rows[0]; ws.append(h)
        for r in rows[1:]:
            ws.append([conv(k,v) for k,v in zip(h,r)])
            for c in ws[ws.max_row]:
                if isinstance(c.value,dt.datetime): c.number_format='dd-mmm-yyyy'
        for i,k in enumerate(h,1):
            c=ws.cell(1,i); c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F3864'); c.alignment=Alignment(vertical='center')
            ws.column_dimensions[get_column_letter(i)].width=min(44,max(len(k),*(len(r[i-1]) for r in rows[1:]))+4)
        ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
    wb.save(ROOT/'01_Data'/folder/out)
