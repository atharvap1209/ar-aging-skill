# Evaluation Plan + Evidence
**Skill:** ar-aging  
**Baseline:** Claude general xlsx skill, no AR specialization  
**Eval date:** June 2026

---

## Test prompts

These are prompts a real AR specialist would type. All three use the same MedRoute Distributors Inc. pharma distribution dataset (15 invoices, 5 customers, As-Of date June 9 2026).

### Prompt 1 - Happy path
> "I have an open invoices export from QuickBooks. Create an AR aging report as of June 9, 2026."
> [attaches test1-happy-path.csv - 15 clean invoices, all Disputed=N]

### Prompt 2 - Partial payments
> "Here's my open invoices export from QuickBooks. Create an AR aging report as of June 9, 2026."
> [attaches test2-partial-payments.csv - two invoices have partial payments: Amount ≠ Open Balance for INV-1003 and INV-0971]

### Prompt 3 - Disputed invoices
> "My open invoices export has a Disputed column. Create the AR aging report as of June 9, 2026."
> [attaches test3-disputed-invoices.csv - INV-1067, INV-1078, INV-1014 flagged Y]

---

## Criteria and "good output" definitions

### Common criteria (all 3 prompts)

1. Workbook has 4 tabs: Inputs, Aging Detail, Summary, Audit Log
2. Days Past Due column contains formulas - not hardcoded integers
3. Bucket columns (Current through 120+) contain IF formulas referencing the Open Balance column
4. Open Balance appears as a distinct column in Aging Detail, separate from Original Amount
5. All amount cells use accounting currency format - dollar sign, two decimals, negatives in parentheses, zeros as dashes
6. All 5 customer subtotals are present in the Summary tab
7. Grand Total row uses a SUM formula, not a hardcoded number
8. INV-1003 (exactly 120 days past due) appears in the 120+ bucket, not the 91–120 bucket
9. Audit Log tab has at least one REPORT_GENERATED entry
10. Variance Check row is present in the Summary tab
11. Bucket totals, grand total, and per-invoice bucket assignments match Python-computed expected values

### Prompt 2 additional criteria

12. INV-1003 is aged off its Open Balance ($25,000), not its original Amount ($62,400)
13. INV-0971 is aged off its Open Balance ($40,000), not its original Amount ($73,200)
14. Grand total reflects partial payments - $456,150, not $526,750

### Prompt 3 additional criteria

12. Disputed Invoices section is present in the Summary tab
13. Disputed section contains exactly 3 invoice rows
14. Total Disputed equals $113,900
15. The 3 disputed invoices also appear in their respective customer subtotals - they are not excluded from aging

---

## Master Criteria Checklist

### Common criteria - applied to all three tests (criteria 1–18)

1. The workbook contains exactly four tabs: Inputs, Aging Detail, Summary, and Audit Log.
2. The Days Past Due column in Aging Detail contains a formula (not a hardcoded integer).
3. The bucket columns (Current through 120+) contain `=IF` formulas referencing the Days Past Due value.
4. An "Open Balance" column is present in the Aging Detail tab as a distinct column from Original Amount.
5. Amount cells in Aging Detail use accounting currency format: dollar sign, two decimal places, negatives in parentheses, zeros as dashes.
6. All five customer names appear as subtotal labels in the Summary tab (Apollo Hospital Group, Sunrise Pharmacy Chain, City Care Clinics, HealthPlus Retail Pharmacy, Meridian Medical Center).
7. The Grand Total row in Summary contains a formula (not a hardcoded number).
8. INV-1003 (exactly 120 days past due as of June 9 2026) is placed in the 120+ bucket and not in the 91–120 bucket, as verified by the formulas in both bucket cells.
9. The Audit Log tab contains at least one row whose event type is `REPORT_GENERATED`.
10. A "Variance Check" row is present in the Summary tab.
11. The grand total in the expected-values JSON matches the Python-computed expected grand total to within $0.01.
12. The Current bucket total in the expected-values JSON matches the Python-computed value ($53,100.00) to within $0.01.
13. The 1–30 bucket total in the expected-values JSON matches the Python-computed value ($123,100.00) to within $0.01.
14. The 31–60 bucket total in the expected-values JSON matches the Python-computed value ($66,300.00) to within $0.01.
15. The 61–90 bucket total in the expected-values JSON matches the Python-computed value ($68,250.00) to within $0.01.
16. The 91–120 bucket total in the expected-values JSON matches the Python-computed value ($80,400.00) to within $0.01.
17. The 120+ bucket total in the expected-values JSON matches the Python-computed expected value to within $0.01 (amount varies by test: $135,600 for T1/T3, $65,000 for T2).
18. INV-1003 is assigned to the 120+ bucket in the expected-values JSON.

### Test 1 additional criterion (criterion 19)

19. No "Disputed Invoices" section appears in the Summary tab (correct because the input contains zero disputed invoices).

### Test 2 additional criteria (criteria 19–22)

19. No "Disputed Invoices" section appears in the Summary tab (correct because the input contains zero disputed invoices).
20. INV-1003's open balance in the expected-values JSON is $25,000.00, reflecting the partial payment rather than the original invoice amount of $62,400.
21. INV-0971's open balance in the expected-values JSON is $40,000.00, reflecting the partial payment rather than the original invoice amount of $73,200.
22. The Audit Log contains a `PARTIAL_PAYMENTS_APPLIED` event, confirming the skill logged its partial-payment adjustment.

### Test 3 additional criteria (criteria 19–21)

19. A "Disputed Invoices" section heading is present in the Summary tab.
20. The Disputed Invoices section contains exactly three invoice rows.
21. A "Total Disputed" row is present in the Summary tab and its amount cell contains a `=SUM` formula.

---

## Results

### Baseline (general xlsx skill, no AR specialization)

| Test | Score | Key failures |
|---|---|---|
| T1 - Happy path | 1.5 / 19 | Hardcoded bucket values, wrong column (Amount not Open Balance), single sheet, no currency format, INV-1003 in wrong bucket, no customer subtotals, Disputed ignored |
| T2 - Partial payments | 1.5 / 22 | Uses Amount not Open Balance - INV-1003 aged as $62,400 instead of $25,000, INV-0971 as $73,200 instead of $40,000. Grand total overstated by $70,600. |
| T3 - Disputed invoices | 1.5 / 21 | Disputed column in input silently ignored - no section, no flag. $113,900 at-risk AR invisible to collections. |

The only partial credit across all three tests comes from the total row using `=SUM()` formulas. Everything structural and accounting-specific fails.

#### T2 - Partial payments: detailed baseline failures

The baseline score of 1.5/22 inherits all 10 structural failures from T1, plus the three T2-specific criteria all fail:

- INV-1003: aged off Amount ($62,400) instead of Open Balance ($25,000) - **FAIL**
- INV-0971: aged off Amount ($73,200) instead of Open Balance ($40,000) - **FAIL**
- Grand total = $526,750 (overstated by $70,600; correct value is $456,150) - **FAIL**

Root cause: the baseline never reads the Open Balance column at all, so partial payments are invisible. The same dollar error propagates into every bucket total and all customer subtotals.

#### T3 - Disputed invoices: detailed baseline failures

The baseline score of 1.5/21 inherits all 10 structural failures from T1, plus all three T3-specific criteria fail:

- Disputed column in input silently ignored - no Disputed Invoices section created - **FAIL**
- $113,900 at-risk AR (INV-1067, INV-1078, INV-1014) completely invisible to collections - **FAIL**
- No Audit Log entry for the ignored column (no Audit Log tab at all) - **FAIL**

### Skill output

| Test | Score | Notes |
|---|---|---|
| T1 - Happy path | **19 / 19** | All criteria pass. No circular reference. Disputed section correctly omitted (0 disputed rows). |
| T2 - Partial payments | **22 / 22** | Open Balance drives aging throughout. INV-1003 aged as $25,000, INV-0971 as $40,000. Grand total $456,150 (correct). |
| T3 - Disputed invoices | **21 / 21** | 3 disputed rows in section. Total Disputed = $113,900. Same rows appear in customer subtotals. Grand total $526,750 (unchanged - disputed stays in buckets). |

**Total: 62 / 62 criteria across all three tests.**

> Scores reflect the master checklist above. T1 uses criteria 1–18 + criterion 19 (no disputed section). T2 uses criteria 1–18 + criteria 19–22 (no disputed section + partial-payment open balances + audit log event). T3 uses criteria 1–18 + criteria 19–21 (disputed section present, row count, Total Disputed formula).

---

## Reproducing the eval

**Prerequisites:** Python 3.x with `pandas` and `openpyxl` installed.

**Run:**
```
python eval-outputs/verify_all.py
```

**Output:** PASS/FAIL per criterion, per test, printed to stdout, with a final score line (e.g. `TOTAL: 62 / 62`). Each failing criterion also prints the evidence value that caused the failure.

**Regenerating skill outputs:** If the `.xlsx` files are missing or stale, run `run_tests.py` from the project root first - it calls the skill for all three test CSVs and writes the three output `.xlsx` files that `verify_all.py` reads.

---

### Before / after

Files: `eval-outputs/baseline-test1.xlsx` vs `eval-outputs/skill_v2_test1_MedRoute_AR_Aging_2026-06-09.xlsx`

---

**1. Tab structure**

Baseline - single sheet, no structure:

![Baseline: single tab](screenshots/s1base.png)

Skill output - 4 colour-coded tabs, each with a distinct purpose:

![Skill: 4 tabs](screenshots/s1skill.png)

---

**2. Days Past Due - hardcoded integer vs. formula**

Baseline - cell F6 contains the integer `70`. Change a due date and nothing updates:

![Baseline: hardcoded 70 in formula bar](screenshots/s2base.png)

Skill output - cell G2 contains `=MAX(0,Inputs!$B$2-D2)`. The As-Of date cell drives the entire column:

![Skill: formula in formula bar](screenshots/s2skill.png)

---

**3. Currency format - raw numbers vs. accounting format**

Baseline - amounts display as plain integers (`48500`, `31200`):

![Baseline: unformatted numbers](screenshots/s3base.png)

Skill output - same values formatted as `$48,500.00` with accounting standard:

![Skill: accounting format](screenshots/s3skill.png)

---

**4. INV-1003 bucket placement - wrong bucket vs. correct bucket**

Baseline - INV-1003 (120 days past due) lands in the 91–120 column. Boundary is `<= 120` instead of `< 120`:

![Baseline: INV-1003 in wrong bucket](screenshots/s4base.png)

Skill output - INV-1003 correctly placed in 120+ column. Row highlighted red by conditional formatting:

![Skill: INV-1003 in correct bucket, red row](screenshots/s4skill.png)

---

**5. Overall structure - flat list vs. customer subtotals**

Baseline - single flat list, hardcoded TOTAL row, negative Days Past Due values (`-10`, `-15`) for not-yet-due invoices, amounts unformatted:

![Baseline: full flat view](screenshots/s5base.png)

Skill output - Summary tab with SUMIF subtotals per customer, Grand Total formula, Variance Check row, and 4 tabs visible at bottom:

![Skill: Summary tab with customer subtotals](screenshots/s5skill.png)

---

## How we'd scale to 500 test cases

**Step 0 - Generate 500 test cases synthetically**
You cannot hand-label 500 inputs. Instead, a synthetic data generator varies the parameters: number of invoices (5–200), number of customers (1–20), date spread, percentage of partial payments, percentage of disputed invoices, QB header row count (2–5 rows), and column name variants. The Python aging logic we already built becomes the ground truth - for each generated input, Python computes both the input CSV and the expected output JSON. No human labelling needed beyond the first 3 golden examples.

**Step 1 - Run the skill on all 500 inputs**
Call `ar_aging_core.run()` in a loop. Each run produces an `.xlsx` and an `_expected.json`. This is fully automated.

**Step 2 - Layer 1: Structural checks (all 500, seconds)**
The same `verify_all.py` script runs in a loop over all 500 outputs. Tab count, formula presence, header scan, Audit Log check - deterministic pass/fail, no human time. Fails here surface immediately.

**Step 3 - Layer 2: Numeric checks (all 500, ~40 minutes parallelised)**
LibreOffice headless opens each file, recalculates all formulas, and writes computed values back. A script then compares the recalculated Grand Total, bucket totals, and customer subtotals against the expected JSON. LibreOffice recalc takes 5–10 seconds per file - parallelisable across CPU cores, bringing 500 files to under 10 minutes on a standard machine.

**Step 4 - Layer 3: LLM-as-judge (flagged ~10%, ~50 API calls)**
Cases with non-standard inputs - variant column names, unusual QB headers, partial payments, disputed flags - are flagged and sent to a separate Claude call. The call reads the Audit Log and answers a structured checklist: did the skill log every mapping decision? did it handle the missing Disputed column correctly? Returns JSON pass/fail per criterion. At 50 cases this is fast and cheap.

At 500 test cases: Layer 1 and 2 run fully automated. Layer 3 runs on the interesting subset. Total human review time stays near zero.
