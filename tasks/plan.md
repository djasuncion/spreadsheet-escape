# Plan

From `docs/SPEC.md`. No application code until it says `Status: Approved`. Each task is one branch and pull request, with a fresh review before merge. The first also carries the spec.

| # | Task | Work | Accept when | Needs |
|---|---|---|---|---|
| 1 | Scaffold | package.json, lockfile, verify and score scripts, import rules, LICENSE | verify passes on Node 24; score prints NOT RUN | none |
| 2 | Holdout | author subagent in a worktree, then checker subagent | checker passes every section 3 rule; builder sees counts only | 1 |
| 3 | Dev workbook | generator, contract, cases, planted list, fixed workbook | 10 rules, 10 errors, allowed functions only, 40% boundary cases | 1 |
| 4 | Excel answers | COM script, all section 5 states, manifest | hashes verify; at least 8 errors change an output | 3 |
| 5 | Engine | HyperFormula wrapper | 100% of dev answers match Excel | 4 |
| 6 | Extract | cells, graph, hidden items, patterns | every cell and formula is in the extract | 3 |
| 7 | Rules | schema, evaluator, compare | every operation tested; no imports shared with engine | 1 |
| 8 | Score | all section 7 measures, tamper tests | dropped case, changed answer or manifest fails | 4, 5, 7 |
| 9 | Explain | isolated claude -p, code checks, repair rounds, saved run | isolation confirmed; dev pass marks met | 6, 8 |
| 10 | Keep or Fix | patches, replacement rules | 100% in every section 5 state | 9 |
| 11 | Mutation tests | 20 or more changed rules, tables, boundaries | every change reported | 10 |
| 12 | App core | states, roles, audit trail, storage | self-approval blocked; every event logged | 7 |
| 13 | Proof page | both sides, worker, mismatches, Break a rule | criteria 2 to 4; under 30 seconds | 10, 12 |
| 14 | Rules and Errors pages | replay, citations, decisions | criteria 5 and 6 | 13 |
| 15 | App and Report pages | quote screens, scores | criterion 7 | 12, 13 |
| 16 | Browser tests | section 13 list on the built site | e2e passes | 14, 15 |
| 17 | Holdout run | once, from a frozen commit | section 7 marks, run saved | 2, 11 |
| 18 | Finish | REPORT, VIDEO, README, CHANGELOG, fresh review | section 15 checklist | 16, 17 |

## Risks

- **Engine differs from Excel:** task 5 comes before the AI work. Never change saved answers. A holdout difference is a reported miss.
- **AI isolation:** test `--safe-mode` first. If personal instructions still load, do not publish the run.
- **Usage limit shared by ten terminals:** at most 2 subagents, AI calls one at a time.
- **Excel only on this PC:** CI reads saved answers.
