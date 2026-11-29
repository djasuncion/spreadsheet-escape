# Decisions

One line each, newest last: `YYYY-MM-DD: decision. Why.`

- 2026-11-29: Freight quotes, Excel as reference with a live engine, AI-drafted rules, Vercel Hobby, strict pass marks, ledger style, browser-only data. Owner's answers in the spec interview.
- 2026-11-29: GPL-3.0-only, a second workbook for scoring, planted and case counts, simulated confirmations and the demo company name. Recommended options.
- 2026-11-29: The owner approved the spec, with one holdout run instead of three and no tuning afterward.
- 2026-11-29: The holdout and sending its inputs to Claude are on hold until the owner answers. No holdout files exist.
- 2026-11-29: Spec audience and hosting wording updated to the shared rules: personal practice, not commercial.
- 2026-11-29: TypeScript 6, because typescript-eslint 8.74 does not support TypeScript 7.
- 2026-11-29: Kept ExcelJS 4.4.0 despite a moderate uuid advisory (GHSA-w5hq-g745-h8pq). It runs at build time on our own files, and the suggested fix is a downgrade.
- 2026-11-29: An error the AI does not find has no fix to check, so it counts as a miss in the fixes measure. Pass marks unchanged. The planted fix is never given to the app.
- 2026-11-29: HyperFormula needs TRUE and FALSE defined as names, which the engine does.
- 2026-11-29: HyperFormula reads INDEX on a single row with one number as a row number, unlike Excel. The dev workbook gives the column explicitly. A difference like this on a workbook the builder has not seen would be a reported miss.
- 2026-11-29: The dev workbook's weight-break error (E6) never changes an output because the next-break rule cancels it, leaving 9 of 10 errors output-changing in the engine. The spec needs 8. Excel has not confirmed this.
- 2026-11-29: Excel automation was denied by a permission check. Not retried or replaced. The saved Excel answers are blocked until the owner decides.
