"""
Verify all three test outputs against structural AND numeric criteria.
Fix 1 implemented here: expected values JSON compared against formula structure.
"""
import json
from openpyxl import load_workbook

TESTS = [
    {
        "label": "Test 1 — Happy Path",
        "xlsx":  r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs\skill_v2_test1_MedRoute_AR_Aging_2026-06-09.xlsx",
        "json":  r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs\skill_v2_test1_MedRoute_AR_Aging_2026-06-09_expected.json",
        "expected_grand_total": 526750.00,
        "expected_bucket_totals": {"Current":53100,"1-30":123100,"31-60":66300,"61-90":68250,"91-120":80400,"120+":135600},
        "expected_inv1003_bucket": "120+",
        "has_disputed_section": False,
        "partial_payment_invoices": {},
    },
    {
        "label": "Test 2 — Partial Payments",
        "xlsx":  r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs\skill_v2_test2_MedRoute_AR_Aging_2026-06-09.xlsx",
        "json":  r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs\skill_v2_test2_MedRoute_AR_Aging_2026-06-09_expected.json",
        "expected_grand_total": 456150.00,
        "expected_bucket_totals": {"Current":53100,"1-30":123100,"31-60":66300,"61-90":68250,"91-120":80400,"120+":65000},
        "expected_inv1003_bucket": "120+",
        "has_disputed_section": False,
        "partial_payment_invoices": {"INV-1003": 25000.00, "INV-0971": 40000.00},
    },
    {
        "label": "Test 3 — Disputed Invoices",
        "xlsx":  r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs\skill_v2_test3_MedRoute_AR_Aging_2026-06-09.xlsx",
        "json":  r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs\skill_v2_test3_MedRoute_AR_Aging_2026-06-09_expected.json",
        "expected_grand_total": 526750.00,
        "expected_bucket_totals": {"Current":53100,"1-30":123100,"31-60":66300,"61-90":68250,"91-120":80400,"120+":135600},
        "expected_inv1003_bucket": "120+",
        "has_disputed_section": True,
        "expected_disputed_count": 3,
        "expected_disputed_total": 113900.00,
        "partial_payment_invoices": {},
    },
]

all_results = []

for test in TESTS:
    results = []
    print(f"\n{'='*65}")
    print(f"{test['label']}")
    print(f"{'='*65}")

    wb  = load_workbook(test["xlsx"])
    exp = json.load(open(test["json"]))
    ws_ag = wb["Aging Detail"]
    ws_sm = wb["Summary"]
    tabs  = wb.sheetnames
    last  = ws_ag.max_row

    def check(criterion, passed, evidence):
        status = "PASS" if passed else "FAIL"
        results.append((status, criterion, evidence))
        print(f"  [{status}] {criterion}")
        if not passed:
            print(f"         {evidence}")

    # ── STRUCTURAL CHECKS ──────────────────────────────────────────────────
    check("4 tabs present",
          set(["Inputs","Aging Detail","Summary","Audit Log"]).issubset(set(tabs)),
          f"Tabs: {tabs}")

    check("Days Past Due is formula",
          str(ws_ag["G2"].value or "").startswith("="),
          f"G2={ws_ag['G2'].value}")

    check("Bucket cells are formulas",
          str(ws_ag["H2"].value or "").startswith("=IF"),
          f"H2={ws_ag['H2'].value}")

    check("Open Balance column present",
          "Open Balance" in [ws_ag.cell(1,c).value for c in range(1,15)],
          "Header scan")

    check("Accounting format on amounts",
          "$" in (ws_ag.cell(2,6).number_format or "") and "0.00" in (ws_ag.cell(2,6).number_format or ""),
          f"Format: {ws_ag.cell(2,6).number_format}")

    sm_labels = [ws_sm.cell(r,1).value for r in range(1,35)]
    customers = ["Apollo Hospital Group","Sunrise Pharmacy Chain","City Care Clinics",
                 "HealthPlus Retail Pharmacy","Meridian Medical Center"]
    check("All 5 customer subtotals in Summary",
          all(c in sm_labels for c in customers), f"Labels: {[v for v in sm_labels if v]}")

    gt_row = next((r for r in range(1,35) if ws_sm.cell(r,1).value=="Grand Total"), None)
    check("Grand Total row uses formula",
          bool(gt_row) and str(ws_sm.cell(gt_row,2).value or "").startswith("="),
          f"GT row={gt_row}")

    for r in range(2, last+1):
        if ws_ag.cell(r,2).value == "INV-1003":
            p120 = str(ws_ag.cell(r,13).value or "")
            k120 = str(ws_ag.cell(r,12).value or "")
            check("INV-1003 (120 days) in 120+ bucket via formula",
                  ">=120" in p120 and "<120" in k120, f"120+={p120} | 91-120={k120}")
            break

    check("Audit Log has REPORT_GENERATED",
          "Audit Log" in tabs and any(
              wb["Audit Log"].cell(r,2).value == "REPORT_GENERATED"
              for r in range(2,20)),
          "Audit Log scan")

    check("Variance Check row present",
          "Variance Check" in sm_labels, "Summary labels scan")

    # ── FIX 1: NUMERIC VALIDATION (expected JSON vs Python-computed) ────────
    print(f"\n  -- Numeric validation (Fix 1: expected values JSON) --")

    check("Grand total matches expected",
          abs(exp["grand_total"] - test["expected_grand_total"]) < 0.01,
          f"JSON: ${exp['grand_total']:,.2f} | Expected: ${test['expected_grand_total']:,.2f}")

    for bkt, expected_val in test["expected_bucket_totals"].items():
        actual = exp["bucket_totals"].get(bkt, -1)
        check(f"Bucket {bkt} total = ${expected_val:,.2f}",
              abs(actual - expected_val) < 0.01,
              f"JSON: ${actual:,.2f} | Expected: ${expected_val:,.2f}")

    check("INV-1003 assigned to correct bucket",
          exp["invoice_buckets"].get("INV-1003",{}).get("bucket") == test["expected_inv1003_bucket"],
          f"JSON bucket: {exp['invoice_buckets'].get('INV-1003',{}).get('bucket')} | Expected: {test['expected_inv1003_bucket']}")

    # Partial payment checks
    for inv, expected_ob in test["partial_payment_invoices"].items():
        actual_ob = exp["invoice_buckets"].get(inv, {}).get("open_balance", -1)
        check(f"{inv} Open Balance = ${expected_ob:,.2f} (partial payment reflected)",
              abs(actual_ob - expected_ob) < 0.01,
              f"JSON: ${actual_ob:,.2f} | Expected: ${expected_ob:,.2f}")

    # Disputed section
    if test["has_disputed_section"]:
        check("Disputed Invoices section present",
              "Disputed Invoices" in sm_labels, "Summary labels scan")
        # Count disputed rows
        disp_row = next((r for r in range(1,35) if ws_sm.cell(r,1).value=="Disputed Invoices"), None)
        if disp_row:
            data_start = disp_row + 2
            count = sum(1 for r in range(data_start, data_start+10)
                       if ws_sm.cell(r,1).value and
                          ws_sm.cell(r,1).value not in ("Total Disputed","Variance Check"))
            check(f"Disputed section has {test['expected_disputed_count']} rows",
                  count == test["expected_disputed_count"],
                  f"Found: {count} rows")
        tot_row = next((r for r in range(1,35) if ws_sm.cell(r,1).value=="Total Disputed"), None)
        if tot_row:
            tot_formula = ws_sm.cell(tot_row,5).value
            check("Total Disputed uses formula",
                  str(tot_formula or "").startswith("=SUM"), f"Formula: {tot_formula}")
    else:
        check("Disputed section absent (0 disputed invoices)",
              "Disputed Invoices" not in sm_labels, "Summary labels scan")

    # Fix 5 check: PARTIAL_PAYMENTS_APPLIED in audit log if partial payments present
    if test["partial_payment_invoices"]:
        if "Audit Log" in tabs:
            al_details = [wb["Audit Log"].cell(r,3).value for r in range(2,20)
                         if wb["Audit Log"].cell(r,2).value]
            check("PARTIAL_PAYMENTS_APPLIED logged in Audit Log",
                  any("PARTIAL_PAYMENTS" in str(wb["Audit Log"].cell(r,2).value or "")
                      for r in range(2,20)),
                  f"Audit events: {[wb['Audit Log'].cell(r,2).value for r in range(2,15) if wb['Audit Log'].cell(r,2).value]}")

    passed = sum(1 for s,_,_ in results if s=="PASS")
    total  = len(results)
    print(f"\n  SCORE: {passed} / {total}")
    all_results.append((test["label"], passed, total))

print(f"\n{'='*65}")
print("FINAL SUMMARY")
print(f"{'='*65}")
for label, passed, total in all_results:
    print(f"  {label}: {passed}/{total}")
total_p = sum(p for _,p,_ in all_results)
total_t = sum(t for _,_,t in all_results)
print(f"\n  TOTAL: {total_p} / {total_t}")
print(f"  BASELINE: 1.5 / 12 (Test 1 only, structural checks)")
