# Answer Key — Test 1 (Happy Path)
Reference date: 2026-06-09

## Per-Invoice Aging (hand-calculated)

| Customer | Num | Due Date | Open Balance | Days Past Due | Bucket |
|---|---|---|---|---|---|
| Apollo Hospital Group | INV-1041 | 03/31/2026 | $48,500 | 70 | 61–90 |
| Apollo Hospital Group | INV-1067 | 05/15/2026 | $31,200 | 25 | 1–30 |
| Apollo Hospital Group | INV-1089 | 06/19/2026 | $27,800 | not due | Current |
| Sunrise Pharmacy Chain | INV-1003 | 02/09/2026 | $62,400 | 120 | 120+ |
| Sunrise Pharmacy Chain | INV-1022 | 03/30/2026 | $19,750 | 71 | 61–90 |
| Sunrise Pharmacy Chain | INV-1078 | 05/31/2026 | $44,100 | 9 | 1–30 |
| City Care Clinics | INV-1055 | 05/01/2026 | $11,300 | 39 | 31–60 |
| City Care Clinics | INV-1083 | 06/09/2026 | $8,900 | 0 (due today) | Current |
| HealthPlus Retail Pharmacy | INV-0971 | 01/14/2026 | $73,200 | 146 | 120+ |
| HealthPlus Retail Pharmacy | INV-1014 | 03/03/2026 | $38,600 | 98 | 91–120 |
| HealthPlus Retail Pharmacy | INV-1092 | 06/24/2026 | $16,400 | not due | Current |
| Meridian Medical Center | INV-1048 | 04/14/2026 | $55,000 | 56 | 31–60 |
| Meridian Medical Center | INV-1071 | 05/20/2026 | $29,300 | 20 | 1–30 |
| Meridian Medical Center | INV-1009 | 02/24/2026 | $41,800 | 105 | 91–120 |
| Meridian Medical Center | INV-1080 | 06/04/2026 | $18,500 | 5 | 1–30 |

## Aging Bucket Totals (expected)

| Bucket | Amount |
|---|---|
| Current | $53,100.00 |
| 1–30 days | $123,100.00 |
| 31–60 days | $66,300.00 |
| 61–90 days | $68,250.00 |
| 91–120 days | $80,400.00 |
| 120+ days | $135,600.00 |
| **Grand Total** | **$526,750.00** |

_Boundary rule: strict less-than. 91–120 = days ≥ 91 AND days < 120. 120+ = days ≥ 120._
_INV-1003 is exactly 120 days past due → 120+ bucket._

## Customer Subtotals (expected)

| Customer | Total AR |
|---|---|
| Apollo Hospital Group | $107,500.00 |
| Sunrise Pharmacy Chain | $126,250.00 |
| City Care Clinics | $20,200.00 |
| HealthPlus Retail Pharmacy | $128,200.00 |
| Meridian Medical Center | $144,600.00 |
| **Grand Total** | **$526,750.00** |

## Eval Checklist (objectively checkable)
- [ ] Grand total = $526,750.00
- [ ] Bucket totals sum to grand total
- [ ] Customer subtotals sum to grand total  
- [ ] INV-1092 (not yet due) is in Current, not 1-30
- [ ] INV-0971 (146 days) is in 120+, not 91-120
- [ ] No hardcoded totals — all summary cells are formulas
- [ ] All dollar amounts use accounting format ($#,##0.00)
- [ ] "As of" date cell present
- [ ] At least 2 tabs (Inputs + Aging)
- [ ] Days past due calculated via formula referencing As Of date cell, not hardcoded
