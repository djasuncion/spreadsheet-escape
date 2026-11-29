# Spec: Spreadsheet Escape (V1)

Status: Approved

## 1. Objective

Small companies run on one spreadsheet nobody fully understands, and fear replacing it. This demo takes one messy Excel workbook, finds its hidden rules and errors, builds a working app from the confirmed rules, and proves the app gives the same numbers.

**Purpose:** the owner's personal practice in building apps with AI. Not commercial. It may be shown in a video.

**Audience:** anyone curious about the claim, including technical readers who check it.

**First screen:** spreadsheet on the left, app on the right, match result above them. A visitor changes a shipment and both sides recalculate, then runs every test case.

**Demo company:** Larkspur Freight Desk, an invented freight broker. The job is one quote from request to issue. All names, rates and customers are invented and labeled as demo data.

## 2. How it works

1. **Read (plain code).** Extract every cell, formula, defined name, hidden row, column and sheet, validation and comment. Build the cell dependency graph. List hardcoded values and suspicious patterns.
2. **Explain (AI).** Claude Code drafts rules and suspected errors from the extract only, each with cell references and an exact quote of the formula or value.
3. **Check (plain code).** Reject a draft if a cell does not exist, a quote does not match, or an expression is invalid. Run surviving rules against the spreadsheet engine on cases the pipeline generates itself, never the scored cases. Send mismatches back to the AI for at most 3 repair rounds. Whatever is still wrong stays visible as a mismatch.
4. **Confirm (person).** Confirm, edit or reject each rule. Choose Keep or Fix for each error. The app runs confirmed rules only. If a needed rule is missing, it names the rule and gives no number.
5. **Run.** Hand-written screens plus the confirmed rules make the app.
6. **Prove.** Every case goes through both sides. Each mismatch shows its inputs, both values and the first differing cell.

Step 2, including its repair rounds, is the only AI step. The public site shows a saved run, labeled "Replay" with its date and model.

### What makes the proof credible

- **Excel is the reference.** Desktop Excel on the owner's PC calculates the saved answers.
- **The left side runs the workbook's formulas** in HyperFormula, in the browser. It must first match every saved Excel answer.
- **The right side runs the rules** in a separate evaluator that shares no calculation code with HyperFormula and never reads formulas.
- Scoring compares the app with Excel directly, so an engine bug cannot hide an app bug.
- The page shows three separate claims: engine matches Excel, app matches Excel, and app matches engine. Visitor-typed inputs get only the third, and are never described as checked by Excel.
- Money must match in exact cents. Text, booleans and approval levels must be equal. Other numbers agree within 1e-9 (relative, or absolute below 1). An error value matches only the same Excel error.

## 3. The workbooks

### Layout, both workbooks

| Sheet | Holds |
|---|---|
| `Quote` | Inputs, working cells and results |
| `Lanes` | Origin and destination to zone, transit days |
| `Rates` | Rate per hundredweight by zone and weight break, minimum charges |
| `Customers` | Discount tier, terms, special deals, credit hold |
| `Settings` | Fuel table by date, accessorial fees, thresholds, leftover notes |

- **Inputs:** customer, origin, destination, ship date, pallets, weight (lb), length, width and height (in), liftgate, residential, declared value.
- **8 outputs:** billable weight, base charge, fuel surcharge, accessorials, discount, total, margin percent, approval level (`None`, `Manager`, `Owner`).
- The workbook itself rounds money outputs to cents.
- `contract.json` maps each input and output to its cell with valid ranges and options. Pointing at these cells is the person's job, so it is an input to the pipeline, not an answer.
- Allowed formulas: `IF`, `IFS`, `AND`, `OR`, `NOT`, `IFERROR`, `VLOOKUP`, `HLOOKUP`, `INDEX`, `MATCH`, `SUM`, `SUMIF`, `SUMIFS`, `SUMPRODUCT`, `COUNTIF`, `MIN`, `MAX`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `CEILING`, `INT`, `MOD`, `ABS`, `LEFT`, `RIGHT`, `MID`, `LEN`, `TRIM`, `UPPER`, `TEXT`, `VALUE`, `DATE`, `YEAR`, `MONTH`, `DAY`, `WEEKDAY`, arithmetic, comparison and `&`. No volatile functions, macros, pivots, outside links, circular references or spilled arrays.

### Planted items

Each workbook has exactly **10 hidden rules and 10 errors**.

- A **hidden rule** is intended behavior a reader would miss, such as an override for one customer buried in a nested `IF`.
- An **error** is a defect of one type: `hardcoded-over-formula`, `range-too-short`, `wrong-reference`, `number-as-text`, `bad-lookup-mode`, `duplicate-key`, `wrong-boundary`, `inconsistent-formula`, `stale-value`, `unit-mix-up`, `double-count`, `hidden-data`, `swallowed-error` or `ignored-input`.
- At least 8 errors must change an output for some valid input. Dev uses at most 10 of the types, and the holdout author uses at least 8 different types.
- No comment, name or color in a workbook labels a planted item.

| | Dev (the public demo) | Holdout |
|---|---|---|
| Made by | Builder, with a generator script | Fresh subagent (section 8) |
| Purpose | Building, tuning, demo | Final score |
| Cases | 1,000 | 500 |
| Location | `data/dev/` | `eval/holdout/` |

The holdout has the same company, layout, inputs and outputs, with different formulas, rates, rules and errors. It is used only for scoring. Visitors see one workbook.

### Cases

From a seeded generator. At least 40% sit on or beside a boundary (weight breaks, date changes, dimensional breaks, approval thresholds: just below, exact, just above). Every customer, zone and option appears. Cases that produce a workbook error are kept and reported.

### Files in each data folder

| File | Content |
|---|---|
| `workbook.xlsx` | The messy workbook |
| `contract.json` | `{ inputs: {id: {sheet, cell, type, min?, max?, options?}}, outputs: {id: {sheet, cell, type}} }` |
| `cases.json` | `[{ id, inputs: {id: value} }]`, dates as `YYYY-MM-DD` |
| `expected/answers.json` | `[{ id, outputs: {id: value}, keyCells: {"Sheet!A1": value} }]` from Excel, every error kept |
| `expected/planted.json` | `{ rules: [{id, keyCells, description}], errors: [{id, type, keyCells, description, affectsOutput}] }` |
| `manifest.json` | SHA-256 of every other file, Excel version, generator seed, date |

Dev also has `workbook-fixed.xlsx` (recommended fixes applied), `expected/answers-fixed.json` and `expected/single-fixes.json` (section 5). These come from the planted list, not from the AI's proposals. An error the AI did not find has no fix in the app, so its fix cases count as misses. The planted fix is never given to the app.

## 4. Rules, AI run and app

**Rule format.** JSON checked by a Zod schema: id, title, plain explanation, cited cells, exact quotes, `target` cell and an expression tree. Operations come from a fixed list (arithmetic, comparison, logic, if, table lookup, rounding, text, dates). No `eval`, generated code or formula strings. Lookup tables are read from extracted ranges, never retyped by the AI.

**Error format.** id, type, cells, exact quote, explanation, effect, and a proposed fix: a cell patch plus a replacement rule expression.

**AI run.** A script calls `claude -p` in an empty temporary folder outside the repo, with all tools off and no session saved. Only the prompt, extract and repair mismatches are sent. Project and personal instructions, memory, skills and MCP servers must not load. `--safe-mode`, `--tools ""` and `--strict-mcp-config` exist as of 2026-11-29. The builder confirms their effect first. If isolation cannot be ensured, do not publish the run, and log it. At most 10 calls per pipeline run, one at a time. Saved runs hold prompts, outputs, model, date and pipeline commit, with no private paths. Answer keys and scored cases never enter a prompt.

**App, one job end to end:** request, price, approve, issue.

| Role | Can |
|---|---|
| Sales | Create and edit a draft, submit, issue an approved quote |
| Manager | Approve or return quotes needing `Manager` |
| Owner | Approve or return any quote needing approval, confirm rules, set Keep or Fix |

- States: Draft, Submitted, Approved, Returned, Issued. A quote with level `None` is approved on submit. A returned quote can be edited and resubmitted. Nobody approves a quote they created. An issued quote is read-only and keeps the rule version it was priced with.
- Changing rules or Keep/Fix choices makes a new rule version. Open quotes are repriced when next saved, with both totals in the audit trail.
- The audit trail records every create, edit, price, submit, approve, return, issue, rule decision and Keep/Fix change: who, role, time, old and new value. The interface cannot edit or delete entries. Reset clears the whole demo, after a confirmation step.
- Data lives in the visitor's browser. Roles are a switcher labeled "Demo roles, not security". One permission function guards every action, not just hidden buttons.
- The demo starts with confirmations by an invented reviewer, labeled "Simulated confirmation".

## 5. Keep or Fix

- **Keep:** the app copies the error, so its numbers match the original.
- **Fix:** the patch applies to the left-side copy and the corrected rule to the app. Both sides must still match. Changed totals are listed as "changed on purpose" with the error that caused them.
- Excel checks these dev states: all kept (1,000 cases), recommended choices (1,000 cases) and each error fixed alone (100 cases each). Other combinations run live and say "checked by engine, not Excel".
- `data/dev/decisions.json` holds the recommended choices, with at least 3 Keep and 3 Fix.
- The holdout is scored with all errors kept, because a valid fix may differ from another author's fix.

## 6. Public demo

| Page | Content |
|---|---|
| Proof (home) | Spreadsheet left, app right, shared inputs, three match counts, Run all cases, mismatch list |
| Rules | Replay of the AI run, each rule beside its highlighted cells, Confirm, Edit, Reject |
| Errors | Each error, its evidence and effect on totals, Keep or Fix |
| App | Quotes, approval and audit trail |
| Report | Scores, misses, false alarms, command, date, limits |

- "Break a rule" changes one rule on purpose so visitors can see the proof fail. It is labeled, never saved, and undone in one click.
- **Style, ledger and instrument:** paper-white background, ink text, thin rules, monospaced tabular numbers. Green only for a match and red only for a mismatch, always with an icon or word. No gradients, glass, decorative charts or rounded card grids. Light theme only.
- Built on shadcn/ui components, themed so they do not look like the defaults.
- Works from 375 px wide: sides stack and the sheet scrolls inside its own box. WCAG 2.2 AA, usable by keyboard.
- All 1,000 cases run in a web worker in under 30 seconds on the owner's PC without freezing the page.
- No uploads, forms that send data, analytics, cookies or requests to other origins.

**Hosting: Vercel Hobby, static files only, no functions.** The Hobby [terms](https://vercel.com/legal/terms) (section 4, updated October 19, 2026, read November 29, 2026) allow "personal or non-commercial use", which matches the purpose above. The site has no prices, sales, payments or ads, only a GitHub link. The output is plain static files, so it can move hosts.

## 7. Score and pass marks

`npm run score` is deterministic and needs no Excel or AI. It verifies manifest hashes, reruns the engine and app on every case using saved answers and AI runs, prints each number, and exits non-zero on any miss.

| Measure | Dev | Holdout |
|---|---|---|
| Engine matches Excel | 100% of cases | 100% of cases |
| App matches Excel, errors kept | 100% of cases | 100% of cases |
| App matches Excel, recommended choices and single fixes | 100% of cases | not scored |
| Planted rules found | at least 9 of 10 | at least 9 of 10 |
| Planted errors found | at least 9 of 10 | at least 9 of 10 |
| False alarms, rules and errors together | at most 2 | at most 2 |

- **A case matches** when all 8 outputs match. A missing output is a mismatch. No case may be dropped.
- **A rule is found** when a drafted rule targets or cites one of its key cells, and the app's value at that rule's target agrees in every case with the saved Excel value, or with the engine if that cell was not saved. Matching is one to one.
- **An error is found** when a claim has the same type and cites one of its key cells. Matching is one to one.
- Rules and claims may cite at most 12 cells or ranges, each at most 50 cells. Larger ones are rejected.
- **False alarm:** an error claim with no planted match, or a drafted rule whose target value disagrees in any case. Extra correct rules are not false alarms. A real defect nobody planted still counts, and is explained in the report.
- Scoring uses the final AI output before any person's edits. Every rule that passed the code checks counts as confirmed, so the simulated reviewer cannot improve a score.
- Parts that do not exist yet print `NOT RUN`. `npm run score -- --final` fails on any `NOT RUN`. Once a part has a saved result, a miss fails both commands.

**Holdout use.** `npm run holdout` runs the pipeline on `workbook.xlsx` and `contract.json`, saves the run and prints only the section 7 totals. `npm run score` also prints only totals for the holdout until it is closed. The builder must not open `eval/holdout/` or saved holdout runs until the holdout run is finished.

- One run, after code and prompts are frozen in a commit and dev passes. The extract is sent to Claude once. Repair rounds send only the drafted rules and mismatches from pipeline-made cases. Expected answers are never sent.
- No tuning afterward. A failed call that returned no output may be resumed, and is logged.
- The result is published whatever it is. If it misses, do not lower the marks: leave the pull request open, report it and stop.

## 8. Holdout author

Set by the shared rules. A fresh subagent in its own worktree writes `eval/holdout/` from this spec only (sections 2, 3, 5 and 7), without seeing builder code, prompts or `data/dev/`. It calculates the answers with its own desktop Excel instance and closes only that one. It returns file names and counts, never contents. A second fresh subagent checks the files against section 3 and returns pass or fail per rule, without describing planted items.

The builder never opens the holdout. Only the scripts behind `npm run score` and `npm run holdout` read it, and the pipeline reads only the workbook and contract. The repo is public, and author and builder are both Claude, so this is a rule and not a lock. The report says so, and that a subagent of the build wrote the holdout.

## 9. Tech stack

| Part | Choice |
|---|---|
| App | Vite, React, TypeScript (strict), Tailwind CSS, shadcn/ui |
| Spreadsheet side | HyperFormula (GPL-3.0-only, `licenseKey: 'gpl-v3'`) |
| Workbook reading and writing | ExcelJS (MIT), build time only |
| Validation | Zod |
| Tests | Vitest, Playwright with axe |
| Excel answers | By hand in desktop Excel with data tables ([steps](EXCEL.md)). No automation |
| AI | Claude Code CLI on the existing plan |
| CI | Existing workflow, Node 24 |

Current stable versions, locked in `package-lock.json`. The repo is licensed **GPL-3.0-only** because the site ships HyperFormula. The site links to its source and license.

## 10. Commands

```
npm run dev            # site at http://localhost:4109
npm run verify         # lint, typecheck, unit tests, build
npm run score          # section 7; add "-- --final" to require every part
npm run e2e            # Playwright on the built site, port 4209, local only
npm run workbook       # generate the dev workbook, cases and answer key
npm run excel          # prepare and read back hand-made Excel answers; never runs Excel
npm run extract        # step 1, dev workbook
npm run explain        # steps 2 and 3, dev workbook, uses Claude Code
npm run holdout        # pipeline on the holdout, once
```

`verify` and `score` must pass on Linux without Excel, Claude Code or a browser, within the 10-minute CI limit.

## 11. Project structure

```
src/extract/      workbook reader, dependency graph, patterns
src/engine/       HyperFormula wrapper (left side)
src/rules/        rule schema and evaluator (right side)
src/compare/      matching, first differing cell
src/app/          quotes, roles, audit trail, storage
src/ui/           pages and components
src/score/        scoring functions
scripts/          command entry points
prompts/          AI prompts
runs/             saved AI runs
data/dev/         dev workbook, cases, answers
eval/holdout/     holdout (closed to the builder)
tests/, e2e/      unit tests, browser tests
docs/             spec, decisions, report, video script
```

Lint rules forbid imports between `src/engine` and `src/rules`. Only scoring may import `expected/planted.json`, and the pipeline may import nothing under `expected/`.

## 12. Code style

Small pure functions, named exports, no `any`, result values for expected failures, comments only for non-obvious reasons.

```ts
export function compareMoney(app: CellValue, sheet: CellValue): Match {
  if (typeof app !== 'number' || typeof sheet !== 'number') {
    return compareExact(app, sheet);
  }
  return toCents(app) === toCents(sheet) ? { ok: true } : { ok: false, app, sheet };
}
```

## 13. Testing

- **Unit:** every rule operation, matching and tolerance, roles and state changes, schema checks, scoring.
- **Proof of the proof:** change one rule, table value or boundary at a time (at least 20 changes) and confirm a mismatch is reported on cases that reach it. A dropped case, changed answer or changed manifest fails the score.
- **AI output safety:** invented cells, wrong quotes, unknown operations and oversized claims are rejected.
- **Browser:** proof run, break and undo a rule, Keep to Fix, full quote to issue, blocked self-approval, reload, reset, 375 px and 1440 px, axe with no serious or critical issues, no console errors, no outside requests.
- Line coverage of at least 90% in `src/rules`, `src/compare` and `src/score`.

## 14. Boundaries

- **Always:** invented data labeled as demo data; a command and date behind every published number; `verify` and `score` before merging; choices logged in `docs/DECISIONS.md`.
- **Ask first (in the unattended build: do not do it, log it):** dependencies beyond section 9 and what they directly need; pass marks, workbook layout or planted counts; any account or hosting change.
- **Never:** read the holdout early; put answer keys in prompts; hand-edit saved Excel answers or AI runs; drop or filter cases; let the app fall back to spreadsheet values; show a match that was not computed; use a paid service or API key.

## 15. Success criteria

V1 is done when:

1. `npm run verify` and `npm run score -- --final` pass on `main`.
2. The home page shows the workbook and app side by side, and changing an input updates both.
3. Run all cases shows 1,000 of 1,000 for each of the three claims. Both calculations run in the visitor's browser, and the page says the Excel answers are saved.
4. Break a rule produces mismatches naming the first differing cell, and Undo restores the match.
5. Every rule and error opens the cells it cites. Each Keep/Fix change updates both sides and lists totals changed on purpose.
6. Rejecting a needed rule stops the app from giving a number and names the missing rule.
7. A quote needing approval goes from draft to issued across two roles with a complete audit trail. Self-approval is blocked.
8. All section 13 browser tests pass on the built site.
9. `docs/REPORT.md` is a case study: problem, method, the holdout score, each miss and false alarm, limits, what a person should check.
10. `docs/VIDEO.md` is a script for a 60-second video whose shots can all be recorded from the live demo.
11. README, CHANGELOG and LICENSE are complete. The README gets the live URL once hosting is connected.

Criteria 2 to 8 are checked on the local production build. Deployment and the live URL are the owner's step after the build. They are listed in the report and do not hold it up.

## 16. Before the build

The owner approves this spec, and the status line becomes `Status: Approved`. The owner connects Vercel after the build.

## 17. Out of scope (deferred)

- Visitor uploads: excluded by the brief.
- Macros, pivots, outside links: excluded by the brief. Volatile functions and spilled arrays: harder to prove.
- Real logins and a server database: V1 uses browser data.
- Google Sheets, several demo workbooks, PDF quotes, email, dark theme, AI-written screens: not needed for the proof.
- A claim that this works on any spreadsheet: two workbooks with one layout cannot show that, and the report says so.

## 18. Assumptions

Recommended options, used under the shared rules. The owner did not choose these individually:

1. GPL-3.0-only license for the public repo, because of HyperFormula.
2. A second workbook, used only for the holdout score.
3. 10 rules and 10 errors per workbook, with 1,000 and 500 cases.
4. One holdout run with no tuning afterward (set with the approval).
5. The holdout is scored with all errors kept, so fixes are proved only on dev.
6. Confirmations are simulated in the demo, so the owner does not review rules during the build.
7. The name "Larkspur Freight Desk". One web search on 2026-11-29 for "Larkspur Freight" showed no company with that name. That is not a trademark check.
