from openpyxl import load_workbook

wb = load_workbook(r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs\skill_test1_MedRoute_AR_Aging_2026-06-09.xlsx")
results = []

def check(criterion, passed, evidence):
    status = "PASS" if passed else "FAIL"
    results.append((status, criterion, evidence))
    print(f"[{status}] {criterion}")
    print(f"       {evidence}")

print("=" * 70)
print("SKILL TEST 1 — EVAL SCORE")
print("=" * 70)

# 1. Tab count >= 3
tabs = wb.sheetnames
check("3+ tabs (Inputs / Aging Detail / Summary / Audit Log)",
      len(tabs) >= 3,
      f"Found tabs: {tabs}")

# 2. As-Of date is NOT hardcoded text in Aging Detail (it's a formula)
ws_ag = wb["Aging Detail"]
days_formula = ws_ag["G2"].value
check("Days Past Due is a formula (not hardcoded integer)",
      str(days_formula).startswith("="),
      f"G2 = '{days_formula}'")

# 3. Bucket cells are formulas
bucket_h = ws_ag["H2"].value
check("Bucket cells are formulas (not hardcoded numbers)",
      str(bucket_h).startswith("="),
      f"H2 = '{bucket_h}'")

# 4. Uses Open Balance (check column header in Aging Detail)
ag_headers = [ws_ag.cell(1, c).value for c in range(1, 15)]
check("'Open Balance' column present in Aging Detail (not just Amount)",
      "Open Balance" in ag_headers,
      f"Headers: {ag_headers}")

# 5. Currency format on amount columns
e2_fmt = ws_ag.cell(2, 6).number_format
check("Accounting format on Open Balance column",
      "$" in e2_fmt and "0.00" in e2_fmt,
      f"Format string: '{e2_fmt}'")

# 6. Customer subtotals in Summary
ws_sm = wb["Summary"]
col_a = [ws_sm.cell(r, 1).value for r in range(1, 20)]
customers = ["Apollo Hospital Group","Sunrise Pharmacy Chain","City Care Clinics",
             "HealthPlus Retail Pharmacy","Meridian Medical Center"]
all_present = all(c in col_a for c in customers)
check("Customer subtotals present in Summary (all 5 customers)",
      all_present,
      f"Summary col A: {[v for v in col_a if v]}")

# 7. Grand total formula in Summary
gt_row = None
for r in range(1, 25):
    if ws_sm.cell(r, 1).value == "Grand Total":
        gt_row = r; break
if gt_row:
    gt_formula = ws_sm.cell(gt_row, 2).value
    check("Grand Total row uses formula (not hardcoded)",
          str(gt_formula).startswith("="),
          f"Grand Total B{gt_row} = '{gt_formula}'")
else:
    check("Grand Total row present", False, "Grand Total row not found")

# 8. INV-1003 in 120+ bucket (strict less-than boundary)
for r in range(2, 20):
    if ws_ag.cell(r, 2).value == "INV-1003":
        cur = ws_ag.cell(r, 8).value   # Current
        p120 = ws_ag.cell(r, 13).value  # 120+
        k120 = ws_ag.cell(r, 12).value  # 91-120
        check("INV-1003 (120 days) in 120+ bucket, not 91-120",
              str(p120).startswith("=") and not str(k120).startswith("=F"),
              f"120+ col M = '{p120}' | 91-120 col L = '{k120}'")
        break

# 9. Audit Log tab exists and has REPORT_GENERATED entry
if "Audit Log" in tabs:
    ws_al = wb["Audit Log"]
    al_events = [ws_al.cell(r, 2).value for r in range(2, 20) if ws_al.cell(r, 2).value]
    check("Audit Log present with REPORT_GENERATED entry",
          "REPORT_GENERATED" in al_events,
          f"Events logged: {al_events}")
else:
    check("Audit Log tab present", False, "Tab not found")

# 10. No hardcoded totals in Summary (grand total row uses formulas)
if gt_row:
    all_formulas = all(str(ws_sm.cell(gt_row, c).value or "").startswith("=")
                       for c in range(2, 8))
    check("All Grand Total bucket cells are formulas",
          all_formulas,
          f"GT row cells: {[ws_sm.cell(gt_row, c).value for c in range(2, 8)]}")

# 11. Variance row present in Summary
var_vals = [ws_sm.cell(r, 1).value for r in range(1, 25)]
check("Variance check row present in Summary",
      "Variance Check" in var_vals,
      f"Summary labels: {[v for v in var_vals if v]}")

# 12. Disputed section present in Summary
check("Disputed Invoices section present in Summary",
      "Disputed Invoices" in var_vals,
      f"Summary labels: {[v for v in var_vals if v]}")

print()
passed = sum(1 for s,_,_ in results if s == "PASS")
print(f"SCORE: {passed} / {len(results)}")
print()
print("BASELINE vs SKILL comparison:")
print(f"  Baseline: 1.5 / 12")
print(f"  Skill:    {passed} / {len(results)}")
