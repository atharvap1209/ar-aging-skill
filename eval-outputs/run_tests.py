"""Run all three tests using the shared core module."""
from ar_aging_core import run
from datetime import date

AS_OF = date(2026, 6, 9)
BASE  = r"C:\Users\HP\dev\luecine-excel-skill\eval-outputs"

# ── TEST 1: Happy path ────────────────────────────────────────────────────────
TEST1 = """MedRoute Distributors Inc.
Open Invoices
As of June 09, 2026

Customer,Type,Date,Num,Due Date,Amount,Open Balance,Disputed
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

# ── TEST 2: Partial payments ──────────────────────────────────────────────────
TEST2 = """MedRoute Distributors Inc.
Open Invoices
As of June 09, 2026

Customer,Type,Date,Num,Due Date,Amount,Open Balance,Disputed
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

# ── TEST 3: Disputed invoices ─────────────────────────────────────────────────
TEST3 = """MedRoute Distributors Inc.
Open Invoices
As of June 09, 2026

Customer,Type,Date,Num,Due Date,Amount,Open Balance,Disputed
Apollo Hospital Group,Invoice,03/01/2026,INV-1041,03/31/2026,48500.00,48500.00,N
Apollo Hospital Group,Invoice,04/15/2026,INV-1067,05/15/2026,31200.00,31200.00,Y
Apollo Hospital Group,Invoice,05/20/2026,INV-1089,06/19/2026,27800.00,27800.00,N
Sunrise Pharmacy Chain,Invoice,01/10/2026,INV-1003,02/09/2026,62400.00,62400.00,N
Sunrise Pharmacy Chain,Invoice,02/28/2026,INV-1022,03/30/2026,19750.00,19750.00,N
Sunrise Pharmacy Chain,Invoice,05/01/2026,INV-1078,05/31/2026,44100.00,44100.00,Y
City Care Clinics,Invoice,04/01/2026,INV-1055,05/01/2026,11300.00,11300.00,N
City Care Clinics,Invoice,05/10/2026,INV-1083,06/09/2026,8900.00,8900.00,N
HealthPlus Retail Pharmacy,Invoice,12/15/2025,INV-0971,01/14/2026,73200.00,73200.00,N
HealthPlus Retail Pharmacy,Invoice,02/01/2026,INV-1014,03/03/2026,38600.00,38600.00,Y
HealthPlus Retail Pharmacy,Invoice,05/25/2026,INV-1092,06/24/2026,16400.00,16400.00,N
Meridian Medical Center,Invoice,03/15/2026,INV-1048,04/14/2026,55000.00,55000.00,N
Meridian Medical Center,Invoice,04/20/2026,INV-1071,05/20/2026,29300.00,29300.00,N
Meridian Medical Center,Invoice,01/25/2026,INV-1009,02/24/2026,41800.00,41800.00,N
Meridian Medical Center,Invoice,05/05/2026,INV-1080,06/04/2026,18500.00,18500.00,N"""

tests = [
    (TEST1, "skill_v2_test1_MedRoute_AR_Aging_2026-06-09.xlsx", "Test 1 — Happy Path"),
    (TEST2, "skill_v2_test2_MedRoute_AR_Aging_2026-06-09.xlsx", "Test 2 — Partial Payments"),
    (TEST3, "skill_v2_test3_MedRoute_AR_Aging_2026-06-09.xlsx", "Test 3 — Disputed Invoices"),
]

for raw, fname, label in tests:
    print(f"\n{'='*60}")
    print(f"Running: {label}")
    result = run(raw, AS_OF, f"{BASE}\\{fname}")
    print(f"  Company:    {result['company_name']}")
    print(f"  Invoices:   {result['num_invoices']} across {result['num_customers']} customers")
    print(f"  Total AR:   ${result['total_ar']:,.2f}")
    print(f"  Disputed:   {result['num_disputed']}")
    print(f"  Variance:   ${result['variance']:,.2f}")
    if result["as_of_warnings"]:
        for w in result["as_of_warnings"]:
            print(f"  WARNING:    {w}")
    print(f"  Audit log:  {len(result['audit_log'])} entries")
    print(f"  Take a look at the Excel sheet here:\n  {result['output_path']}")
    print(f"  Expected values: {result['json_path'].split(chr(92))[-1]}")
