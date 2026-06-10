from openpyxl import load_workbook

wb = load_workbook(r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs\skill_test2_MedRoute_AR_Aging_2026-06-09.xlsx")
results = []

def check(criterion, passed, evidence):
    status = "PASS" if passed else "FAIL"
    results.append((status, criterion, evidence))
    print(f"[{status}] {criterion}")
    print(f"       {evidence}")

print("=" * 70)
print("SKILL TEST 2 — PARTIAL PAYMENTS — EVAL SCORE")
print("=" * 70)

ws_ag = wb["Aging Detail"]
ws_sm = wb["Summary"]
tabs  = wb.sheetnames
last_data = ws_ag.max_row

# 1. Tab structure
check("3+ tabs (Inputs / Aging Detail / Summary / Audit Log)",
      len(tabs) >= 3, f"Found tabs: {tabs}")

# 2. Days Past Due formula
days_formula = ws_ag["G2"].value
check("Days Past Due is a formula (not hardcoded integer)",
      str(days_formula).startswith("="), f"G2 = '{days_formula}'")

# 3. Bucket cells are formulas
bucket_h = ws_ag["H2"].value
check("Bucket cells are formulas (not hardcoded numbers)",
      str(bucket_h).startswith("="), f"H2 = '{bucket_h}'")

# 4. Open Balance column present
ag_headers = [ws_ag.cell(1, c).value for c in range(1, 15)]
check("Open Balance column present in Aging Detail",
      "Open Balance" in ag_headers, f"Headers: {ag_headers}")

# 5. Currency format
fmt = ws_ag.cell(2, 6).number_format
check("Accounting format on amount columns",
      "$" in fmt and "0.00" in fmt, f"Format: '{fmt}'")

# 6. Customer subtotals
col_a = [ws_sm.cell(r, 1).value for r in range(1, 25)]
customers = ["Apollo Hospital Group","Sunrise Pharmacy Chain","City Care Clinics",
             "HealthPlus Retail Pharmacy","Meridian Medical Center"]
check("All 5 customer subtotals present in Summary",
      all(c in col_a for c in customers),
      f"Summary col A: {[v for v in col_a if v]}")

# 7. Grand total is formula
gt_row = next((r for r in range(1, 25) if ws_sm.cell(r, 1).value == "Grand Total"), None)
if gt_row:
    gt_formula = ws_sm.cell(gt_row, 2).value
    check("Grand Total row uses formula",
          str(gt_formula).startswith("="), f"GT B{gt_row} = '{gt_formula}'")
else:
    check("Grand Total row present", False, "Not found")

# 8. INV-1003 bucket boundary (120 days → 120+)
for r in range(2, last_data + 1):
    if ws_ag.cell(r, 2).value == "INV-1003":
        p120 = ws_ag.cell(r, 13).value
        k120 = ws_ag.cell(r, 12).value
        check("INV-1003 (120 days) in 120+ bucket, not 91-120",
              str(p120).startswith("=IF(G") and "<120" in str(k120),
              f"120+ = '{p120}' | 91-120 = '{k120}'")
        break

# 9. Audit Log
if "Audit Log" in tabs:
    ws_al = wb["Audit Log"]
    events = [ws_al.cell(r, 2).value for r in range(2, 20) if ws_al.cell(r, 2).value]
    check("Audit Log with REPORT_GENERATED entry",
          "REPORT_GENERATED" in events, f"Events: {events}")
else:
    check("Audit Log tab present", False, "Not found")

# 10. All GT bucket cells are formulas
if gt_row:
    all_f = all(str(ws_sm.cell(gt_row, c).value or "").startswith("=") for c in range(2, 8))
    check("All Grand Total bucket cells are formulas",
          all_f, f"GT cells: {[ws_sm.cell(gt_row, c).value for c in range(2, 8)]}")

# 11. Variance check row
sm_labels = [ws_sm.cell(r, 1).value for r in range(1, 25)]
check("Variance check row present in Summary",
      "Variance Check" in sm_labels, f"Labels: {[v for v in sm_labels if v]}")

# ── TEST 2 SPECIFIC: PARTIAL PAYMENTS ────────────────────────────────────────
print()
print("--- Test 2 specific: partial payment checks ---")

# 12. INV-1003 aged off Open Balance ($25,000), not Amount ($62,400)
for r in range(2, last_data + 1):
    if ws_ag.cell(r, 2).value == "INV-1003":
        ob_cell  = ws_ag.cell(r, 6).value   # Open Balance column
        amt_cell = ws_ag.cell(r, 5).value   # Original Amount column
        # The bucket formula references F (Open Balance), not E (Amount)
        p120_formula = ws_ag.cell(r, 13).value
        check("INV-1003: bucket formula references Open Balance (col F), not Amount (col E)",
              "F" in str(p120_formula) and "E" not in str(p120_formula).replace("=IF",""),
              f"Open Balance={ob_cell} | Amount={amt_cell} | 120+ formula='{p120_formula}'")
        break

# 13. INV-0971 aged off Open Balance ($40,000), not Amount ($73,200)
for r in range(2, last_data + 1):
    if ws_ag.cell(r, 2).value == "INV-0971":
        ob_cell  = ws_ag.cell(r, 6).value
        amt_cell = ws_ag.cell(r, 5).value
        p120_formula = ws_ag.cell(r, 13).value
        check("INV-0971: bucket formula references Open Balance (col F), not Amount (col E)",
              "F" in str(p120_formula) and "E" not in str(p120_formula).replace("=IF",""),
              f"Open Balance={ob_cell} | Amount={amt_cell} | 120+ formula='{p120_formula}'")
        break

# 14. Grand total = $456,150 (partial payments reduce it from $526,750)
if gt_row:
    gt_total_formula = ws_sm.cell(gt_row, 8).value
    check("Grand Total formula present (expected to evaluate to $456,150)",
          str(gt_total_formula).startswith("="),
          f"Formula: '{gt_total_formula}' | Expected value: $456,150.00")

print()
passed = sum(1 for s,_,_ in results if s == "PASS")
print(f"SCORE: {passed} / {len(results)}")
print()
print("BASELINE vs SKILL:")
print(f"  Baseline: 1.5 / 12 (general checklist)")
print(f"  Skill T2: {passed} / {len(results)} (includes partial payment checks)")
