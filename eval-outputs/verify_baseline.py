from openpyxl import load_workbook

wb = load_workbook(r'C:\Users\HP\dev\luecine-excel-skill\eval-outputs\baseline-test1.xlsx')
print(f"Sheets: {wb.sheetnames}")

ws = wb.active
print(f"\n--- Spot checks ---")

# Check tab count
print(f"Tab count: {len(wb.sheetnames)} (expected: 3)")

# Check As-Of date cell — is it a formula or hardcoded text?
asof = ws['A3'].value
print(f"As-Of cell A3: '{asof}' | is formula: {str(asof).startswith('=')}")

# Check if total cells are formulas
total_row = 21
e_total = ws.cell(row=total_row, column=5).value
g_total = ws.cell(row=total_row, column=7).value
print(f"Total row E (Amount total): '{e_total}' | is formula: {str(e_total).startswith('=')}")
print(f"Total row G (Current total): '{g_total}' | is formula: {str(g_total).startswith('=')}")

# Check if bucket cells are formulas or hardcoded
sample_bucket_cell = ws.cell(row=6, column=7).value  # First data row, Current col
print(f"Bucket cell G6: '{sample_bucket_cell}' | is formula: {str(sample_bucket_cell).startswith('=')}")

# Check Days Past Due cell — formula or hardcoded?
days_cell = ws.cell(row=6, column=6).value
print(f"Days Past Due F6: '{days_cell}' | is formula: {str(days_cell).startswith('=')}")

# Check currency format on amount column
amount_cell = ws.cell(row=6, column=5)
print(f"Amount cell E6 value: {amount_cell.value} | format: '{amount_cell.number_format}'")

# Check if Disputed column exists anywhere
col_headers = [ws.cell(row=5, column=c).value for c in range(1, 14)]
print(f"\nColumn headers: {col_headers}")
print(f"'Disputed' in headers: {'Disputed' in col_headers}")

# Check for customer subtotals
all_col_a = [ws.cell(row=r, column=1).value for r in range(6, 22)]
print(f"\nCol A (customer/label) values: {all_col_a}")

# Check INV-1003 bucket (should be 120+ with strict less-than, baseline probably puts it in 91-120)
for row in range(6, 21):
    num = ws.cell(row=row, column=2).value
    if num == 'INV-1003':
        bucket_vals = {
            'Current(G)': ws.cell(row=row, column=7).value,
            '1-30(H)': ws.cell(row=row, column=8).value,
            '31-60(I)': ws.cell(row=row, column=9).value,
            '61-90(J)': ws.cell(row=row, column=10).value,
            '91-120(K)': ws.cell(row=row, column=11).value,
            '120+(L)': ws.cell(row=row, column=12).value,
        }
        print(f"\nINV-1003 bucket assignment: {bucket_vals}")
        print(f"Expected: 120+(L) = 62400.00, all others None")
