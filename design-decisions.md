# Design Decisions — AR Aging Excel Skill
**Project:** Luecine AI Take-Home Assignment — Build an "Accounting Excel" Skill  
**Workflow chosen:** Accounts Receivable (AR) Aging Report  
**Last updated:** 2026-06-10

**Attribution key:**
- `[User]` — decision made by you, whether by explicitly choosing, approving a proposal, or pushing back and shaping the outcome. If Claude asked and you responded, it's yours.
- `[Claude]` — decision made autonomously by Claude without asking you. You may have seen the result but were never asked to approve the decision itself.

---

## User Definition `[User]`
- **Who:** In-house AR specialist at a mid-size company
- **Core needs:**
  - Speed — no manual work, no copy-paste from accounting software
  - Accuracy — no one-time-use Excel files; workbook must be formula-driven and auditable
- **NOT:** bookkeeper, accounting firm staff, CFO. This is the person who runs and sends the aging report periodically.

---

## Input Format `[User]`
- **Source:** Raw CSV / Excel export from QuickBooks (Open Invoices report)
- **Includes:** QB-style header rows (company name, report title, as-of date) before column headers
- **Core columns in QB export:**
  - `Customer` — customer name
  - `Type` — transaction type (Invoice, etc.)
  - `Date` — invoice date (MM/DD/YYYY)
  - `Num` — invoice number (QB calls it "Num" not "Invoice #")
  - `Due Date` — payment due date (MM/DD/YYYY)
  - `Amount` — original invoice total (plain decimal, no $ in CSV)
  - `Open Balance` — amount still owed after any partial payments
  - `Disputed` — Y/N column added manually by user (not native to QB)
- **Input formatting:** Plain CSV — no currency symbols, no formulas, no color

---

## Scope: What's IN for MVP

| Feature | Decision | Attribution |
|---|---|---|
| Partial payments | IN — `Open Balance` < `Amount` drives aging, not `Amount` | `[User]` |
| Disputed invoices | IN — included in aging buckets normally, flagged in a separate summary section at bottom | `[User]` — logic confirmed: disputed ≠ uncollectable |
| Standard aging buckets | IN — Current (not yet due), 1–30, 31–60, 61–90, 91–120, 120+ days past due | `[User]` |
| Bucket boundary rule | IN — strict less-than: 91–120 = days ≥ 91 AND days < 120; 120+ = days ≥ 120 | `[User]` — explicitly chose strict less-than |
| Customer subtotals | IN | `[User]` |
| Grand total tied to AR balance | IN | `[User]` |
| "As of" date reference cell | IN — single input cell all formulas reference | `[User]` |
| Formula-driven output | IN — no hardcoded totals | `[User]` |
| Accounting number format | IN — `$#,##0.00;($#,##0.00)` | `[Claude]` — format string never discussed |
| Multi-tab structure | IN — `Inputs` / `Aging Detail` / `Summary` / `Audit Log` tabs | `[User]` — Audit Log tab decision was explicit |
| Conditional formatting colours | 120+ red, 91–120 orange | `[Claude]` — specific colours never discussed |

---

## Scope: What's OUT for MVP (explicit exclusions)

| Feature | Reason | Attribution |
|---|---|---|
| Multi-currency | Complexity > MVP value; single USD only | `[User]` |
| Credit memos | Edge case; separate workflow | `[User]` |
| Early payment discounts (2/10 net 30) | Don't net these; show gross invoice amounts | `[Claude]` — proposed and user did not push back |
| Customer deposits / prepayments | Not in standard QB open invoice export | `[Claude]` |
| Write-offs (bad debt already removed) | Already removed from books; not in open invoices | `[Claude]` |
| Multi-entity / intercompany consolidation | Different report entirely | `[Claude]` |
| Retainages (construction holdbacks) | Industry-specific, not pharma distribution | `[Claude]` |
| Progress billing / milestone invoices | Not applicable to pharma distribution | `[Claude]` |
| Tax gross-up / net-down | Show full invoice amount as-is | `[Claude]` |
| PDF input | Unreliable extraction, different toolchain | `[User]` — confirmed out of scope |
| Audit Log full column list | Future scope | `[User]` — explicitly deferred |

---

## Disputed Invoices Logic `[User]`
- **Decision:** Included in aging buckets (not excluded)
- **Rationale:** Disputed ≠ uncollectable. Dispute is active, resolution possible, collections must track it. Removing from aging would understate AR balance and hide cash flow risk.
- **Display:** Normal aging bucket row + separate "Disputed Invoices Summary" section at bottom of report with customer, invoice, amount, and dispute note.

---

## Test Data Design
- **Industry:** Pharma distribution (aligns with Luecine AI's pharma focus)
- **Format:** QB-style header rows included (realistic to what user would paste)
- **Data:** Human-readable by skimming — clear company names, round-ish invoice amounts, obvious aging spread
- **Reference date for aging:** 2026-06-09 (today)
- **Three test CSVs:**
  1. Happy path — 15 clean invoices, no complications
  2. Partial payments — same base + 2 invoices with partial payments
  3. Disputed invoices — same base + 3 invoices flagged as disputed

---

## Evaluation Approach
- **Method:** Run same prompt against (a) general Excel skill baseline and (b) custom skill
- **Criteria:** Objectively checkable per output (not "looks professional")
- **Golden dataset:** 5 hand-labeled input/output pairs
- **LLM-as-judge:** Separate Claude call scores each output against criteria checklist
- **Scaling note:** At 500 test cases — automated criteria checking via openpyxl + LLM-as-judge for judgment calls

---

## Input Modes
- **Accepted:** Pasted CSV text, attached CSV file, attached XLSX file
- **XLSX input:** IN scope — QB exports to XLSX natively, openpyxl reads it, same parsing logic applies
- **PDF input:** OUT of scope for MVP — unreliable extraction, different toolchain. Document in Reflection as future scope.
- Parsing logic is identical regardless of input mode — skip metadata rows, detect header by content

## Response Format
- After generating, Claude response must include file path:
  "Take a look at the Excel sheet here: [full path]"
- Filename convention: `[CompanyName]_AR_Aging_[YYYY-MM-DD].xlsx`
- As-Of date in filename, not today's date

## Invocation & Date Handling `[User]`
- **Invocation:** User types `/ar-aging` and pastes the CSV. If the As-Of date is in the message, skill proceeds. If not, skill asks explicitly before running. Never silently defaults.
- **As-Of date:** Always explicit — never default to today. Accountant might skip it, use wrong date, and send the report. One explicit question prevents a silent error.

## Hardcoded vs Formula Rule `[User]` — you caught the contradiction, Claude clarified the distinction, you approved
- **Input cells** (`As_Of_Date`, `Company_Name` on Inputs tab) ARE intentionally hardcoded — blue text, user-controlled. This is correct by design.
- **Calculation cells** (bucket amounts, days past due, subtotals, grand totals, VARIANCE) must NEVER be hardcoded — always formulas referencing input cells or other formula cells.
- The rule "nothing hardcoded" means: no hardcoded values in calculation cells. It does NOT apply to designated input cells.
- This distinction must be explicit in the skill or Claude will attempt to make input cells formula-driven, which breaks the workbook.

## Aging Calculation Rules
- Source column (Open Balance not Amount): `[User]`
- Bucket boundaries (strict less-than): `[User]`
- Zero vs empty in unused bucket cells: `[User]` — Claude proposed, you said empty is not preferred
- Never block, always flag (variance behaviour): `[User]` — Claude proposed, you confirmed with the "mai khud hi kar lunga" reasoning
- **Source column:** Always use `Open Balance` for aging amounts — never `Amount`
- **Bucket boundaries:** Strict less-than. 91–120 = days >= 91 AND days < 120. 120+ = days >= 120
- **Unused bucket cells:** Contain `0`, not empty. Accounting format `$#,##0.00;($#,##0.00);-` renders them as `-`. Standard financial report style.
- **Totals discrepancy — never block, always flag:**
  - Produce the file regardless
  - Add red VARIANCE row in Summary tab: "⚠ Bucket totals ($X) ≠ Open Balance sum ($Y). Variance: $Z"
  - Log in Audit Log with variance amount
  - Surface in Claude's response message
  - Rationale: hard stop abandons the user ("mai khud hi kar lunga"). File in hand + loud flag is always better than no file.

## Column Mapping & Audit Log Rules `[User]`
- Canonical match → proceed silently
- Variant match → map + log in Audit Log tab
- Mandatory field missing → hard stop, tell user which field is missing and what names are accepted
- `Disputed` column absent → notify user in response ("Disputed column not found. Proceeding without disputed invoices section. Logged in Audit Log."), proceed immediately, log absence — no confirmation round trip. Principle: notify on proceed, ask only on stop.
- Other optional fields absent → log in Audit Log only, no user notification
- Audit Log tab does NOT record full input column list — that is explicitly future scope (noted in Reflection)

## Workbook Tab Structure
- `Inputs` — raw data as received
- `Aging Detail` — line-by-line with bucket assignments
- `Summary` — by customer subtotals + grand total + disputed section. ALL values must be formulas referencing Aging Detail — no hardcoded numbers
- `Audit Log` — every judgment call, column mapping, explicit absence notifications, As-Of date used

## Summary Tab Rules
- Customer subtotals: SUMIF formulas referencing Aging Detail tab
- Grand total: SUM of customer subtotal rows — formula, not hardcoded
- Disputed section: lists rows where Disputed=Y — SUMIF or filtered reference, not hardcoded values
- Disputed rows appear in BOTH customer subtotal (complete exposure) AND disputed section below (collections view)
- VARIANCE row: formula comparing grand total to SUM(Open Balance) on Inputs tab

## Open Questions
- [ ] Define pass/fail threshold per criterion for eval scoring
- [x] Confirm column name variants — handled via explicit variant table in SKILL.md
- [x] Skill produces `.xlsx` via Python/openpyxl — full control over cell formats, formula strings, conditional formatting; auditable and reproducible

## Process: Adversarial Subagent Review `[User]`
- Before finalizing documentation, spawn an adversarial subagent to red-team the skill design, eval, and implementation
- Agent is given no context from the main conversation — cold read only
- Findings feed into the Reflection and may trigger SKILL.md or eval updates
- Rationale: documentation should be grounded in real gaps found by a critic, not hypothetical self-assessment

## Implementation Fixes (from first run) `[Claude]` — autonomous, flagged as process breach
- Named ranges (`As_Of_Date`) cause circular reference popup in Excel — dropped entirely. Use direct cell reference `Inputs!$B$2` everywhere.
- Days Past Due formula: `=MAX(0, Inputs!$B$2 - DueDate)` — not-yet-due invoices show 0, not negative numbers
- Disputed section: only rendered when at least 1 invoice has Disputed=Y. Zero disputed rows → section omitted, Audit Log notes it.

## Post-Adversarial Fixes `[Claude]` — autonomous, process breach noted
- Fix 1 (numeric validation) and Fix 4 (blank row cleaning): purely technical, reasonable to proceed autonomously
- Fix 2 (As-Of date validation), Fix 3 (duplicate detection), Fix 5 (amount delta logging): had design implications (block vs warn, what counts as duplicate, where to surface the info) — should have had a Q&A pass first before implementing

## Specific Eval Tests to Add
- [ ] QB header row count variation: test with 2-row header (no blank row, no report title) — verifies content-detection not row-count assumption
- [ ] QB header row count variation: test with 5-row header (extra blank row) — same
- [ ] Clean CSV with no QB header at all (column names start at row 1) — skill should still find header row correctly
