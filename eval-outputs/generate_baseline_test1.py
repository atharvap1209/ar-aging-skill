import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from io import StringIO
from datetime import date

CSV_DATA = """Customer,Type,Date,Num,Due Date,Amount,Open Balance,Disputed
Apollo Hospital Group,Invoice,03/01/2026,INV-1041,03/31/2026,48500.00,48500.00,N
Apollo Hospital Group,Invoice,04/15/2026,INV-1067,05/15/2026,31200.00,31200.00,N
Apollo Hospital Group,Invoice,05/20/2026,INV-1089,06/19/2026,27800.00,27800.00,N
Sunrise Pharmacy Chain,Invoice,01/10/2026,INV-1003,02/09/2026,62400.00,62400.00,N
Sunrise Pharmacy Chain,Invoice,02/28/2026,INV-1022,03/30/2026,19750.00,19750.00,N
Sunrise Pharmacy Chain,Invoice,05/01/2026,INV-1078,05/31/2026,44100.00,44100.00,N
City Care Clinics,Invoice,04/01/2026,INV-1055,05/01/2026,11300.00,11300.00,N
City Care Clinics,Invoice,05/10/2026,INV-1083,06/09/2026,8900.00,8900.00,N
HealthPlus Retail Pharmacy,Invoice,12/15/2025,INV-0971,01/14/2026,73200.00,73200.00,N
HealthPlus Retail Pharmacy,Invoice,02/01/2026,INV-1014,03/03/2026,38600.00,38600.00,N
HealthPlus Retail Pharmacy,Invoice,05/25/2026,INV-1092,06/24/2026,16400.00,16400.00,N
Meridian Medical Center,Invoice,03/15/2026,INV-1048,04/14/2026,55000.00,55000.00,N
Meridian Medical Center,Invoice,04/20/2026,INV-1071,05/20/2026,29300.00,29300.00,N
Meridian Medical Center,Invoice,01/25/2026,INV-1009,02/24/2026,41800.00,41800.00,N
Meridian Medical Center,Invoice,05/05/2026,INV-1080,06/04/2026,18500.00,18500.00,N"""

df = pd.read_csv(StringIO(CSV_DATA))
df['Date'] = pd.to_datetime(df['Date'])
df['Due Date'] = pd.to_datetime(df['Due Date'])

today = date(2026, 6, 9)
df['Days Past Due'] = (pd.Timestamp(today) - df['Due Date']).dt.days

def get_bucket(days):
    if days <= 0:
        return 'Current'
    elif days <= 30:
        return '1-30'
    elif days <= 60:
        return '31-60'
    elif days <= 90:
        return '61-90'
    elif days <= 120:
        return '91-120'
    else:
        return '120+'

df['Bucket'] = df['Days Past Due'].apply(get_bucket)

wb = Workbook()
ws = wb.active
ws.title = "AR Aging Report"

# Title rows (date hardcoded as plain text — no reference cell)
ws['A1'] = 'MedRoute Distributors Inc.'
ws['A1'].font = Font(bold=True, size=13, name='Arial')
ws['A2'] = 'AR Aging Report'
ws['A2'].font = Font(bold=True, size=11, name='Arial')
ws['A3'] = f'As of {today.strftime("%B %d, %Y")}'
ws['A3'].font = Font(size=10, name='Arial')

# Column headers
headers = ['Customer', 'Invoice #', 'Invoice Date', 'Due Date',
           'Amount', 'Days Past Due',
           'Current', '1-30 Days', '31-60 Days', '61-90 Days', '91-120 Days', '120+ Days']
for col, h in enumerate(headers, 1):
    cell = ws.cell(row=5, column=col, value=h)
    cell.font = Font(bold=True, name='Arial')
    cell.fill = PatternFill('solid', start_color='D9D9D9')

BUCKET_COL = {'Current': 7, '1-30': 8, '31-60': 9, '61-90': 10, '91-120': 11, '120+': 12}

# Data rows — bucket amounts hardcoded, days calculated in Python
for i, (_, row) in enumerate(df.iterrows(), 6):
    ws.cell(row=i, column=1, value=row['Customer']).font = Font(name='Arial')
    ws.cell(row=i, column=2, value=row['Num']).font = Font(name='Arial')
    ws.cell(row=i, column=3, value=row['Date'].strftime('%m/%d/%Y')).font = Font(name='Arial')
    ws.cell(row=i, column=4, value=row['Due Date'].strftime('%m/%d/%Y')).font = Font(name='Arial')
    # BUG 1: uses Amount not Open Balance
    ws.cell(row=i, column=5, value=row['Amount']).font = Font(name='Arial')
    # BUG 2: days past due is a hardcoded integer, not a formula
    ws.cell(row=i, column=6, value=int(row['Days Past Due'])).font = Font(name='Arial')
    # BUG 3: bucket value is a hardcoded number, not a formula
    ws.cell(row=i, column=BUCKET_COL[row['Bucket']], value=row['Amount']).font = Font(name='Arial')

# Totals row — formulas used (this part the general skill does OK)
total_row = 6 + len(df)
ws.cell(row=total_row, column=1, value='TOTAL').font = Font(bold=True, name='Arial')
ws.cell(row=total_row, column=5, value=f'=SUM(E6:E{total_row-1})').font = Font(bold=True, name='Arial')
for col in range(7, 13):
    cl = get_column_letter(col)
    ws.cell(row=total_row, column=col, value=f'=SUM({cl}6:{cl}{total_row-1})').font = Font(bold=True, name='Arial')

# No currency formatting — plain numbers
# No multi-tab structure — single sheet
# No conditional formatting
# No customer subtotals
# Disputed column completely ignored

ws.column_dimensions['A'].width = 28
ws.column_dimensions['B'].width = 12
ws.column_dimensions['C'].width = 13
ws.column_dimensions['D'].width = 13
ws.column_dimensions['E'].width = 14
ws.column_dimensions['F'].width = 14
for col in ['G', 'H', 'I', 'J', 'K', 'L']:
    ws.column_dimensions[col].width = 13

output_path = r'C:\Users\HP\dev\luecine-excel-skill\eval-outputs\baseline-test1.xlsx'
wb.save(output_path)
print(f'Saved: {output_path}')
