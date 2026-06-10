# Baseline Eval Score — Test 1 (Happy Path)
**File:** baseline-test1.xlsx  
**Model:** Claude (general xlsx skill, no AR specialization)  
**Prompt:** "I have an open invoices export from QuickBooks. Please create an AR aging report from this data."

---

## Checklist Results

| # | Criterion | Result | Evidence |
|---|---|---|---|
| 1 | Grand total = $526,750.00 | PASS | `=SUM(E6:E20)` formula present |
| 2 | Bucket totals are formulas (not hardcoded) | PARTIAL | Total row uses `=SUM()` but the values being summed are hardcoded integers, not formulas |
| 3 | Bucket amounts are formula-driven | FAIL | G6, H6 etc. are raw hardcoded numbers (`62400` not `=IF(...)`) |
| 4 | Days past due is a formula referencing As-Of date | FAIL | F6 = `70` (integer), not `=AsOfDate - DueDate` |
| 5 | "As of" date is an input reference cell | FAIL | A3 = text string `"As of June 09, 2026"` — hardcoded, not updateable |
| 6 | Dollar amounts use accounting format (`$#,##0.00`) | FAIL | Format is `General` — shows `48500` not `$48,500.00` |
| 7 | At least 3 tabs (Inputs / Aging Detail / Summary) | FAIL | 1 sheet only: `AR Aging Report` |
| 8 | Customer subtotals present | FAIL | No grouping — flat list only |
| 9 | Disputed column present and handled | FAIL | Column absent from output entirely |
| 10 | INV-1003 (120 days) lands in 120+ bucket | FAIL | In `91-120` bucket — boundary is `<= 120` not `< 120` |
| 11 | Uses Open Balance, not Amount, for aging | FAIL | Column E header is `Amount` — uses wrong source column |
| 12 | Conditional formatting (90+ red, 61-90 orange) | FAIL | No conditional formatting |

**Score: 1.5 / 12** (Grand total formula = full pass; bucket total = half credit)

---

## Failure Taxonomy

### Critical (break accounting trust)
- **Wrong source column**: aging off `Amount` not `Open Balance` — partial payments would be invisible
- **Hardcoded bucket values**: change a date, nothing updates
- **Wrong bucket boundary**: INV-1003 miscategorized — $62,400 in wrong aging period
- **No currency format**: numbers look like raw data, not a professional report

### Structural (missing professional standard)
- **Single sheet**: no separation of inputs vs. calculations vs. summary
- **No customer subtotals**: can't see exposure per customer at a glance
- **Hardcoded As-Of date**: re-running next month means manually editing a string

### Feature gaps (our additions)
- **Disputed column ignored**: lost information — collections can't identify at-risk AR
- **No conditional formatting**: 120+ days invoices look identical to current ones
