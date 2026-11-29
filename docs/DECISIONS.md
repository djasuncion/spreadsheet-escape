# Decisions

One line each, newest last: `YYYY-MM-DD: decision. Why.`

- 2026-11-29: Freight quotes, Excel as reference with a live engine, AI-drafted rules, Vercel Hobby, strict pass marks, ledger style, browser-only data. Owner's answers in the spec interview.
- 2026-11-29: GPL-3.0-only, a second workbook for scoring, planted and case counts, simulated confirmations and the demo company name. Recommended options.
- 2026-11-29: The owner approved the spec, with one holdout run instead of three and no tuning afterward.
- 2026-11-29: The holdout and sending its inputs to Claude are on hold until the owner answers. No holdout files are in the repository.
- 2026-11-29: Spec audience and hosting wording updated to the shared rules: personal practice, not commercial.
- 2026-11-29: TypeScript 6, because typescript-eslint 8.74 does not support TypeScript 7.
- 2026-11-29: Kept ExcelJS 4.4.0 despite a moderate uuid advisory (GHSA-w5hq-g745-h8pq). It runs at build time on our own files, and the suggested fix is a downgrade.
- 2026-11-29: An error the AI does not find has no fix to check, so it counts as a miss in the fixes measure. Pass marks unchanged. The planted fix is never given to the app.
- 2026-11-29: HyperFormula needs TRUE and FALSE defined as names, which the engine does.
- 2026-11-29: HyperFormula reads INDEX on a single row with one number as a row number. Excel is expected to read it as a column (not yet confirmed). The dev workbook gives the column explicitly. A difference like this on a workbook the builder has not seen would be a reported miss.
- 2026-11-29: The dev workbook's weight-break error (E6) never changes an output because the next-break rule cancels it, leaving 9 of 10 errors output-changing in the engine. The spec needs 8. Excel has not confirmed this.
- 2026-11-29: Excel automation was denied by a permission check. Not retried or replaced. The saved Excel answers are blocked until the owner decides.
- 2026-11-29: The engine runs with leapYear1900 off. With it on, weekdays were one day wrong.
- 2026-11-29: HyperFormula rounds the raw binary number (ROUND(1.005,2) gives 1). The engine replaces ROUND, ROUNDUP and ROUNDDOWN with decimal rounding from 15 significant digits, written separately from the rule evaluator. The left side is therefore HyperFormula plus this change. Expected Excel behavior is assumed, not yet confirmed by Excel, and both sides could share the same mistake until it is.
- 2026-11-29: A new test first expected a changed weight-break boundary to be detected. No case can detect it, because the next-break rule cancels it, so the expectation was wrong. The test now records that. 21 rule changes and 1 table change are still each reported.
- 2026-11-29: Excel is not automated. A person produces the dev answers with Excel data tables, following docs/EXCEL.md. `npm run excel` only prepares the files and reads them back. Replaces the COM script in SPEC sections 9 and 10 for the dev workbook.
- 2026-11-29: Each single fix is checked on every tenth case (100 cases), chosen without looking at any result.
- 2026-11-29: An earlier commit lowered the Owner total threshold to 4,000, saying no valid input reached 6,000. That was false: only a sample had been checked, and large shipments do pass 6,000 in the engine. The threshold is 6,000 again, with cases built to land below, on and above it.
- 2026-11-29: No dev case has a margin of exactly 18 or 10, because margin is an unrounded quotient. A wrong comparison exactly at those two limits would not be detected. Cases sit on both sides.
