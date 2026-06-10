# Product Brief - AR Aging Excel Skill
**Workflow:** Accounts Receivable Aging Report  
**Prepared:** June 2026

---

## Who is the user?

An **in-house AR specialist** at a mid-size company (50–500 employees) who runs aging reports on a regular cycle - weekly for collections, monthly for close. This person lives in QuickBooks and Excel, knows what an aging report should look like, and has zero patience for tools that slow them down or require cleanup.

Their two non-negotiable needs:

- **Speed** - the report should be ready without manual bucketing, reformatting, or copy-pasting from QuickBooks. They paste their export, the report comes back.
- **Accuracy** - the workbook must be auditable and re-runnable. A report they send to the controller cannot have hardcoded totals that break when an invoice date changes.

They are NOT: a bookkeeper learning accounting, a CFO who reads summaries, or an accounting firm staff member managing multiple clients. That scope would demand different things.

---

## Top 3 use cases and what "good output" means

### 1. Weekly collections run
**Trigger:** AR specialist exports open invoices from QuickBooks on Monday morning, needs the aging report before the 10am collections standup.

**Good output means:**
- Report is produced in under 60 seconds from CSV to Excel
- Every invoice appears in exactly one bucket; bucket column totals sum to the grand total
- 120+ days invoices are visually flagged (red) so collections knows where to start
- Disputed invoices are listed separately so collections doesn't waste time chasing contested balances

### 2. Month-end close
**Trigger:** Last working day of the month. AR balance on the balance sheet must match the aging report grand total exactly.

**Good output means:**
- As-Of date is a named input cell - the controller can verify the date the report was run
- Grand total ties to Open Balance sum (Variance Check row is blank/zero)
- All bucket totals are formula-driven - auditor can trace every number back to source data
- No hardcoded values in calculation cells

### 3. Partial payment reconciliation
**Trigger:** Customer pays part of an invoice. AR specialist wants to see the correct remaining exposure, not the original invoice amount.

**Good output means:**
- Aging runs off `Open Balance`, not `Amount` - partial payments are automatically reflected
- Original Amount and Open Balance both visible side-by-side in Aging Detail tab
- Difference is implicit and auditable (no hidden adjustments)

---

## Scope

### In MVP
- Single currency (USD)
- Partial payments (via Open Balance column)
- Disputed invoice flagging (Y/N column, separate summary section)
- Standard aging buckets: Current, 1–30, 31–60, 61–90, 91–120, 120+ (strict less-than at 120)
- QuickBooks Open Invoices export as input (CSV or XLSX, with QB-style header rows)
- 4-tab workbook: Inputs / Aging Detail / Summary / Audit Log
- Conditional formatting: 120+ days red, 91–120 orange
- Traceable audit log per report

### Deliberately left out
| Feature | Reason |
|---|---|
| Multi-currency | Requires exchange rate inputs - different workflow |
| Credit memos | Reduces AR balance; separate reconciliation step |
| Early payment discounts | Show gross amounts; discount tracking is separate |
| Customer deposits / prepayments | Not in Open Invoices export |
| Write-offs | Already removed from books before export |
| Multi-entity consolidation | Different report entirely |
| PDF input | Unreliable extraction; QuickBooks exports CSV/XLSX natively |

The exclusions are not permanent - they are future scope once the core workflow is validated.

---

## How we'd measure success if this shipped

**Proxy metrics (measurable without user surveys):**

| Metric | Target | How to measure |
|---|---|---|
| Zero formula errors on open | 0 circular references, #REF!, #DIV/0! | Automated check on every generated file |
| Grand total ties | Variance Check = $0 on 100% of clean inputs | Logged in Audit Log per run |
| Bucket assignment accuracy | 100% on golden dataset (42/42 criteria) | Automated eval harness |
| Disputed section accuracy | Correct count and total on inputs with Y flags | Automated eval harness |
| Time to report | Not defined - depends on row count and input complexity. Requires SME input to set a realistic SLA before this becomes a trackable metric. | Measurable at skill invocation once threshold is agreed |

**Leading indicator to watch:** If the Audit Log shows repeated `COLUMN_MAPPED` events for the same variant (e.g., "Invoice Number" always mapped to "Num"), that's a signal to promote the variant to canonical - the user's data source differs from our assumption.

**What we'd watch for as a failure signal:** If users start opening the file and immediately making manual edits to the formula cells, the skill has produced something they don't trust. The audit trail makes this visible.
