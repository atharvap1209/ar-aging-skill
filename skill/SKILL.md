---
name: ar-aging
description: Creates a professional AR aging report (.xlsx) from a QuickBooks open invoices export. Use when the user pastes invoice data or attaches a CSV/XLSX file and asks for an aging report, aging analysis, or AR report.
---

## When to use this skill

Invoke when the user provides invoice data (pasted CSV, attached .csv, or attached .xlsx)
and asks for an aging report, AR aging, receivables report, or overdue analysis.

**Before running — As-Of date check:**
If the user has not specified an As-Of date in their message, stop and ask:
> "What date should I use as the As-Of date for this report? (e.g., May 31, 2026)"
Do not proceed until the user provides it. Do not default to today's date under any circumstance.

---

### Expected input schema

**Mandatory fields** — stop if these cannot be identified, tell the user which field is missing and what names are accepted:

| Field | Canonical name | Accepted variants |
|---|---|---|
| Customer name | `Customer` | `Client`, `Customer Name`, `Client Name` |
| Due date | `Due Date` | `Due`, `Payment Due Date`, `Payment Date` |
| Open balance | `Open Balance` | `Balance Due`, `Outstanding Balance`, `Balance` |

**Optional fields:**

| Field | Canonical name | Accepted variants | If absent |
|---|---|---|---|
| Invoice number | `Num` | `Invoice #`, `Invoice Number`, `Number`, `Inv #` | Log in Audit Log |
| Invoice date | `Date` | `Invoice Date`, `Transaction Date` | Log in Audit Log |
| Transaction type | `Type` | `Transaction Type` | Log in Audit Log |
| Original amount | `Amount` | `Invoice Amount`, `Total`, `Gross Amount` | Log in Audit Log |
| Disputed flag | `Disputed` | `Dispute`, `Status`, `In Dispute` | Notify user, proceed, log |

**Column mapping rules:**
- Exact canonical match → proceed silently
- Accepted variant match → map to canonical name, log the mapping in Audit Log
- Mandatory field unresolvable → stop, tell user exactly which field is missing and what names are accepted
- Disputed absent → notify user in response: "Disputed column not found. Proceeding without disputed invoices section. Logged in Audit Log." Proceed immediately. Do not ask for confirmation.

**Unsupported input formats:**
- PDF files → tell user: "PDF input is not supported. Please export your invoices as CSV or XLSX from QuickBooks and reattach."

---

Do NOT use this skill for:
- Generic spreadsheet requests with no invoice data
- Accounts payable aging (different workflow)
- Reformatting an already-aged report
- Invoice creation or editing

---

## Step 1 — Parse the input

QuickBooks exports include company metadata rows above the actual column headers.
The number of these rows varies by QB version. Example structure:

    [Company name]
    [Report title e.g. "Open Invoices"]
    [As-of line e.g. "As of May 31, 2026"]
    [Optional blank row]
    Customer | Due Date | Open Balance | ...  ← actual header row

Do not assume a fixed row position. Scan rows top to bottom; the first row
containing a recognized mandatory column name is the header row.
Extract the company name from Row 1 regardless.

**After finding the header row:**
- All rows below are invoice data
- Stop at the first fully blank row after data begins
- If a row contains "Total" or "Grand Total" in the customer column, drop it
  and log: `QB_ROW_DROPPED | Detected and excluded QB-generated subtotal row`

**Run column mapping** (per schema above) before any calculations begin.

---

## Step 2 — Calculate aging

**As-Of date:** Write the user-provided date into named cell `As_Of_Date`
on the Inputs tab. All aging formulas reference this cell — never hardcode
the date anywhere else in the workbook.

**Days past due per invoice:**
Formula: `= As_Of_Date - Due Date`
If result is negative (not yet due) → treated as 0, assigned to Current bucket.
Always use `Open Balance` as the aging amount — never `Amount`.

**Bucket assignment — strict less-than boundaries:**

| Bucket | Condition |
|---|---|
| Current | days <= 0 |
| 1–30 | days >= 1 AND days <= 30 |
| 31–60 | days >= 31 AND days <= 60 |
| 61–90 | days >= 61 AND days <= 90 |
| 91–120 | days >= 91 AND days < 120 |
| 120+ | days >= 120 |

Each invoice appears in exactly one bucket.
Unused bucket cells contain 0 — not empty. Accounting number format renders them as "-".

**Totals check — never block, always flag:**
After calculating, verify: SUM of all bucket columns = SUM of Open Balance column.
If they don't match:
- Produce the file regardless
- Add red VARIANCE row in Summary tab: "⚠ Bucket totals ($X) ≠ Open Balance sum ($Y). Variance: $Z"
- Log: `VARIANCE_DETECTED | Bucket total $X ≠ Open Balance sum $Y. Variance: $Z`
- Surface in Claude's response message before the file path

---

## Step 3 — Build the workbook

### Tab 1: Inputs
- Strip QB header rows, paste raw invoice data starting from the column header row
- Named input cell `As_Of_Date` at top with label "As of Date:" — blue text `(0,0,255)`
- Named input cell `Company_Name` at top with label "Company:" — blue text `(0,0,255)`
- Input cells are intentionally hardcoded user inputs. Do not make them formulas.
- Do not apply formatting changes to the raw data — this is the source of truth

### Tab 2: Aging Detail
Columns (in order):
`Customer | Num | Invoice Date | Due Date | Original Amount | Open Balance | Days Past Due | Current | 1–30 | 31–60 | 61–90 | 91–120 | 120+ | Disputed`

- Days Past Due: `=Inputs!As_Of_Date - [@Due Date]` — formula, not hardcoded integer
- Bucket columns: IF formula per row
  - Current: `=IF([@[Days Past Due]]<=0, [@[Open Balance]], 0)`
  - 1–30: `=IF(AND([@[Days Past Due]]>=1, [@[Days Past Due]]<=30), [@[Open Balance]], 0)`
  - 31–60: `=IF(AND([@[Days Past Due]]>=31, [@[Days Past Due]]<=60), [@[Open Balance]], 0)`
  - 61–90: `=IF(AND([@[Days Past Due]]>=61, [@[Days Past Due]]<=90), [@[Open Balance]], 0)`
  - 91–120: `=IF(AND([@[Days Past Due]]>=91, [@[Days Past Due]]<120), [@[Open Balance]], 0)`
  - 120+: `=IF([@[Days Past Due]]>=120, [@[Open Balance]], 0)`
- All calculation cells are formulas. Nothing hardcoded.
- Conditional formatting rules (not static fills):
  - Days Past Due >= 120 → red fill on entire row
  - Days Past Due >= 91 AND < 120 → orange fill on entire row
  - Disputed = "Y" → italic text on entire row
- Freeze row 1 (column headers always visible)

### Tab 3: Summary
- Customer subtotals: one row per customer, SUMIF formulas referencing Aging Detail per bucket column
- Grand total row: SUM of all customer subtotal rows — formula, not hardcoded
- All values are formulas referencing Aging Detail — nothing hardcoded
- Disputed invoices section below grand total:
  - Header: "Disputed Invoices"
  - Lists each Disputed=Y row: Customer | Num | Bucket | Open Balance
  - These rows also appear in customer subtotals above — both views are present
  - Subtotal of disputed amounts: SUMIF formula
- VARIANCE row: `=grand_total - SUM(Inputs!Open_Balance_col)` — red fill if non-zero, hidden if zero
- Freeze row 1
- Green text `(0,128,0)` on all cells pulling from Aging Detail tab

### Tab 4: Audit Log
Columns: `Timestamp | Event Type | Detail`

Event types:
- `COLUMN_MAPPED` — variant column name detected and mapped to canonical
- `COLUMN_ABSENT` — optional column not found in input
- `QB_ROW_DROPPED` — QB-generated subtotal row excluded
- `VARIANCE_DETECTED` — bucket totals do not tie to Open Balance sum
- `REPORT_GENERATED` — final entry, always present

Final row always:
`[timestamp] | REPORT_GENERATED | Company: [name], As-Of: [date], Invoices processed: [n], Total AR: $[amount]`

---

## Step 4 — Formatting standards

### Number formats
- All amount columns: `$#,##0.00;($#,##0.00);-`
  Negatives in parentheses. Zeros as "-". No exceptions.
- Days Past Due: integer, no decimals
- Dates: `MM/DD/YYYY` throughout
- Do not use General format on any cell containing a number or date

### Color coding
- Blue text `(0,0,255)`: input cells only — `As_Of_Date`, `Company_Name`
- Black text `(0,0,0)`: all formula and calculation cells
- Green text `(0,128,0)`: Summary tab cells referencing Aging Detail
- Grey fill `(217,217,217)`: all column header rows
- Red fill: conditional formatting rule — Days Past Due >= 120
- Orange fill: conditional formatting rule — Days Past Due >= 91 AND < 120
- Red fill + bold: VARIANCE row in Summary (only when variance ≠ 0)

### Font and structure
- Arial, size 11 for all data rows
- Arial, size 12 bold for section headers
- Arial, size 10 for Audit Log rows
- Column widths: Customer = 28, Num = 12, dates = 13, amount columns = 16
- Tab colors: Inputs = grey, Aging Detail = blue, Summary = green, Audit Log = yellow

---

## Guardrails — never violate these

1. **Never use `Amount` for aging.** Always use `Open Balance`. Partial payments
   live in the gap between them. Using `Amount` silently overstates AR.

2. **Never hardcode a calculation cell.** Days past due, bucket amounts, subtotals,
   grand totals, VARIANCE — always formulas. Input cells (`As_Of_Date`, `Company_Name`)
   are the only permitted hardcoded values.

3. **Never default the As-Of date.** If the user did not provide one, ask.
   Do not use today's date silently.

4. **Never use minus sign for negatives.** Always parentheses.
   Format: `$#,##0.00;($#,##0.00);-`

5. **Never apply color fills as static assignments on data rows.** Use Excel
   conditional formatting rules so fills update when data changes.

6. **Never assume QB header row position.** Detect by content.

7. **Never silently transform or drop input data.** Every drop, mapping, or
   substitution goes to Audit Log. Disputed column absent → tell user, then log.

8. **Never produce a file with formula errors.**
   (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A)
   Run recalc verification before saving. Fix all errors before delivering the file.

9. **Never block output when totals don't tie.** Produce the file, flag the
   variance loudly in Summary and Audit Log, surface in response message.

10. **Never leave the Audit Log empty.** Minimum one entry: REPORT_GENERATED.

---

## Examples

### Example 1 — CSV input (pasted or attached)

**User:**
> /ar-aging as of May 31, 2026
>
> [pastes CSV text or attaches .csv file]
>
> MedRoute Distributors Inc.
> Open Invoices
> As of June 09, 2026
>
> Customer,Type,Date,Num,Due Date,Amount,Open Balance,Disputed
> Apollo Hospital Group,Invoice,03/01/2026,INV-1041,03/31/2026,48500.00,48500.00,N
> ...

**Claude responds:**
"AR aging report generated for MedRoute Distributors Inc. — 15 invoices processed, $526,750 total AR across 4 customers. Audit Log written.

Take a look at the Excel sheet here: [full file path]/MedRoute_AR_Aging_2026-05-31.xlsx"

---

### Example 2 — Attached XLSX, Disputed column absent

**User:**
> /ar-aging as of May 31, 2026
> [attaches open_invoices.xlsx — no Disputed column]

**Claude responds:**
"Disputed column not found. Proceeding without disputed invoices section. Logged in Audit Log.

AR aging report generated for MedRoute Distributors Inc. — 15 invoices processed, $526,750 total AR.

Take a look at the Excel sheet here: [full file path]/MedRoute_AR_Aging_2026-05-31.xlsx"

---

### Out of scope inputs
- PDF → "PDF input is not supported. Please export your invoices as CSV or XLSX from QuickBooks and reattach."
