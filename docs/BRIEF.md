# Spreadsheet Escape: brief

Input for `/spec`. Demand and competitors have not been researched beyond a quick search on 2026-11-29.

## Wow moment
Spreadsheet on the left, working app on the right, with a proof that the numbers match.

## V1
- One invented company, one messy Excel workbook of about 5 sheets, built for this demo.
- Plain code reads formulas, links and hardcoded values. AI explains the hidden rules, each with its cell reference.
- A person confirms each rule and decides which spreadsheet errors to keep or fix.
- The app covers one job end to end, with roles and an audit trail, on demo data.
- Many generated inputs run through both; any mismatch is shown.
- Public demo: the finished app and comparison are live; the AI step is replayed. No upload of visitor files.

## Score
Share of generated cases that match, and planted rules and errors found, missed or wrongly reported.

## Limits
- Lead with the match proof: spreadsheet-to-app tools already exist.
- No macros, pivot tables or outside links in V1.

## Cost
$0 beyond the existing Claude plan and PC. Nothing runs unless it is started.

## Finished means
Working demo, case study (`docs/REPORT.md`) with scores and misses, and a script for a 60-second video.

## To decide in the spec
- Tech stack, and where the public demo is hosted (check that the host's terms allow portfolio use)
- Pass marks for the score
- Who creates `eval/holdout/`, so the builder does not tune on it
- Visual style
