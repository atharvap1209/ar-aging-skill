# Reflection

## Biggest tradeoffs

**Eval validates Python logic, not Excel formula execution.**
The numeric validation layer checks bucket totals and grand totals against Python-computed expected values - not against what Excel actually calculates when a user opens the file. If a formula has the right structure but evaluates to a wrong number due to a cell reference error, the eval passes it. The correct fix is running LibreOffice headless to recalculate formulas and compare the live output. We built the architecture for it but didn't close the loop. The eval gives confidence in our Python logic; it does not fully guarantee the Excel formulas are correct end-to-end.

**As-Of date is always explicit - never defaulted.**
Every time the skill runs, if the user doesn't provide an As-Of date, it stops and asks. This adds one round trip on every invocation. A sensible default - today's date, or the last day of the previous month - would make the workflow faster. We chose not to default because an AR specialist might miss the prompt, use the wrong date, and send an incorrect report to the controller. One wrong aging report sent to finance costs more than one extra question asked every time. The tradeoff is friction for safety.

**Eval assumptions that could be wrong.**
The eval only validated clean, well-formed QuickBooks exports. If a user's data has edge cases - invoices with zero amounts, negative open balances, duplicate invoice numbers across multiple exports, or disputes tracked in memo fields rather than a Disputed column - the skill would silently produce output without flagging the issue. These are exactly the kinds of inputs real AR teams work with. The eval was designed to pass on what we built, not to fail on what we didn't anticipate.

## What I'd do with more time

**Run the QB header variation tests.** The skill detects the header row by content, not position - but we never tested it against non-standard QB exports. Three specific cases need covering: a 2-row header with no blank row, a 5-row header with an extra blank, and a clean CSV with no QB metadata at all. These are logged as known gaps and would be the first tests added.

**Wire up LLM-as-judge for the Audit Log.** The Audit Log is the most interesting eval surface - it records every decision the skill made: column mappings, dropped rows, missing columns, variance flags. A structured Claude call that reads the Audit Log and answers a checklist against the input data would verify the skill's reasoning, not just its output structure. Right now we check what the skill produced; this would check whether it understood the data correctly.

**Build the production golden dataset with an SME.** The 3 test cases here were fabricated and self-verified. Before this skill ships, I'd sit with an accounting SME and hand-label a set of 20 examples - a mix of correct outputs and intentionally wrong ones (wrong bucket assignments, miscalculated totals, missing disputed flags). Having bad examples in the golden dataset is as important as having good ones: the eval needs to fail loudly on known failures, not just pass on known successes.

## What I'd want from an accounting subject-matter expert

**Bucket boundary conventions by industry.** We chose strict less-than at 120 days, but different industries and firms use different conventions. A pharma distributor's credit terms are typically Net 30 or Net 45 - do their aging reports treat "exactly 30 days past due" as 1–30 or 31–60? An SME would know the market standard and flag if our convention doesn't match what QuickBooks itself produces.

**What the controller actually checks.** We built a Variance Check row that flags when bucket totals don't tie to Open Balance sum. But what else does the controller look for when they receive this report? Are there other sanity checks an experienced accountant would run on first glance that we're not surfacing? An SME could give us a 10-minute "what would make me reject this report" walkthrough that would be worth 20 hours of research.

**Disputed invoice handling in practice.** We decided that disputed invoices should appear in aging buckets and also be listed separately. But in real firms, does finance ever exclude disputed amounts from the AR balance reported to the CFO? Or is inclusion always correct? The accounting treatment of disputed AR has real implications for allowance for doubtful accounts estimation - an SME would know whether our approach matches what auditors expect.

**Show me the most common data quality problems you see in QB exports - duplicate invoices, missing due dates, zero-balance open items, manual journal entries mixed into AR.** Our eval tested clean fabricated data. We have not validated the skill against real-world messiness, and an SME session looking at actual exports would surface edge cases that fabricated test data cannot.
