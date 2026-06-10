import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from io import StringIO
from datetime import date

today = date(2026, 6, 9)
OUTPUT_PATH = r'C:\Users\HP\dev\luecine-excel-skill\eval-outputs\baseline-test2.xlsx'

CSV_DATA = """Customer,Type,Date,Num,Due Date,Amount,Open Balance,Disputed
Apollo Hospital Group,Invoice,03/01/2026,INV-1041,03/31/2026,48500.00,48500.00,N
Apollo Hospital Group,Invoice,04/15/2026,INV-1067,05/15/2026,31200.00,31200.00,N
Apollo Hospital Group,Invoice,05/20/2026,INV-1089,06/19/2026,27800.00,27800.00,N
Sunrise Pharmacy Chain,Invoice,01/10/2026,INV-1003,02/09/2026,62400.00,25000.00,N
Sunrise Pharmacy Chain,Invoice,02/28/2026,INV-1022,03/30/2026,19750.00,19750.00,N
Sunrise Pharmacy Chain,Invoice,05/01/2026,INV-1078,05/31/2026,44100.00,44100.00,N
City Care Clinics,Invoice,04/01/2026,INV-1055,05/01/2026,11300.00,11300.00,N
City Care Clinics,Invoice,05/10/2026,INV-1083,06/09/2026,8900.00,8900.00,N
HealthPlus Retail Pharmacy,Invoice,12/15/2025,INV-0971,01/14/2026,73200.00,40000.00,N
HealthPlus Retail Pharmacy,Invoice,02/01/2026,INV-1014,03/03/2026,38600.00,38600.00,N
HealthPlus Retail Pharmacy,Invoice,05/25/2026,INV-1092,06/24/2026,16400.00,16400.00,N
Meridian Medical Center,Invoice,03/15/2026,INV-1048,04/14/2026,55000.00,55000.00,N
Meridian Medical Center,Invoice,04/20/2026,INV-1071,05/20/2026,29300.00,29300.00,N
Meridian Medical Center,Invoice,01/25/2026,INV-1009,02/24/2026,41800.00,41800.00,N
Meridian Medical Center,Invoice,05/05/2026,INV-1080,06/04/2026,18500.00,18500.00,N"""

df = pd.read_csv(StringIO(CSV_DATA))
df['Date'] = pd.to_datetime(df['Date'])
df['Due Date'] = pd.to_datetime(df['Due Date'])
df['Days Past Due'] = (pd.Timestamp(today) - df['Due Date']).dt.days

def get_bucket(days):
    if days <= 0:   return 'Current'
    elif days <= 30: return '1-30'
    elif days <= 60: return '31-60'
    elif days <= 90: return '61-90'
    elif days <= 120: return '91-120'  # BUG: <= instead of <, wrong boundary
    else: return '120+'

df['Bucket'] = df['Days Past Due'].apply(get_bucket)

wb = Workbook()
ws = wb.active
ws.title = "AR Aging Report"

ws['A1'] = 'MedRoute Distributors Inc.'
ws['A1'].font = Font(bold=True, size=13, name='Arial')
ws['A2'] = 'AR Aging Report'
ws['A2'].font = Font(bold=True, size=11, name='Arial')
ws['A3'] = f'As of {today.strftime("%B %d, %Y")}'  # hardcoded text, not a cell reference
ws['A3'].font = Font(size=10, name='Arial')

headers = ['Customer','Invoice #','Invoice Date','Due Date','Amount','Days Past Due',
           'Current','1-30 Days','31-60 Days','61-90 Days','91-120 Days','120+ Days']
for col, h in enumerate(headers, 1):
    cell = ws.cell(row=5, column=col, value=h)
    cell.font = Font(bold=True, name='Arial')
    cell.fill = PatternFill('solid', start_color='D9D9D9')

BUCKET_COL = {'Current':7,'1-30':8,'31-60':9,'61-90':10,'91-120':11,'120+':12}

for i, (_, row) in enumerate(df.iterrows(), 6):
    ws.cell(i,1,str(row['Customer'])).font = Font(name='Arial')
    ws.cell(i,2,str(row['Num'])).font = Font(name='Arial')
    ws.cell(i,3,row['Date'].strftime('%m/%d/%Y')).font = Font(name='Arial')
    ws.cell(i,4,row['Due Date'].strftime('%m/%d/%Y')).font = Font(name='Arial')
    ws.cell(i,5,row['Amount']).font = Font(name='Arial')          # BUG: uses Amount not Open Balance
    ws.cell(i,6,int(row['Days Past Due'])).font = Font(name='Arial')  # BUG: hardcoded integer
    ws.cell(i,BUCKET_COL[row['Bucket']],row['Amount']).font = Font(name='Arial')  # BUG: hardcoded value, uses Amount

total_row = 6 + len(df)
ws.cell(total_row,1,'TOTAL').font = Font(bold=True, name='Arial')
ws.cell(total_row,5,f'=SUM(E6:E{total_row-1})').font = Font(bold=True, name='Arial')
for col in range(7,13):
    cl = get_column_letter(col)
    ws.cell(total_row,col,f'=SUM({cl}6:{cl}{total_row-1})').font = Font(bold=True, name='Arial')

ws.column_dimensions['A'].width = 28
for col in ['B','C','D']: ws.column_dimensions[col].width = 13
for col in ['E','F']: ws.column_dimensions[col].width = 14
for col in ['G','H','I','J','K','L']: ws.column_dimensions[col].width = 13

wb.save(OUTPUT_PATH)
print(f'Saved: {OUTPUT_PATH}')
print(f'NOTE: Baseline uses Amount column (not Open Balance) — INV-1003 aged as $62,400 not $25,000')
print(f'      Baseline grand total will be $526,750 — should be $456,150')
