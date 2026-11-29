# Spreadsheet Escape

Turns a complicated spreadsheet into a working app and proves the numbers match.

**Status:** in development. Not ready to use. All company data is invented demo data.

## Problem
Some teams depend on one spreadsheet whose rules nobody fully understands, so replacing it feels risky.

## Solution
Uncover the hidden rules, build the app, and test it against the spreadsheet on many inputs.

## Tech stack

| Part | Choice |
|---|---|
| App | Vite, React, TypeScript, Tailwind CSS |
| Spreadsheet engine | HyperFormula |
| Workbook files | ExcelJS |
| Validation | Zod |
| Tests | Vitest, Playwright with axe |
| Reference answers | Desktop Excel |
| AI step | Claude Code, run locally and replayed in the demo |

## Commands
`npm run dev`, `npm run verify`, `npm run score`.

## License
[GPL-3.0-only](LICENSE), because the site includes HyperFormula.

## Versioning policy
[Semantic Versioning](https://semver.org/), with changes in [CHANGELOG.md](CHANGELOG.md).

## Project Guidelines for AI Contributors
Follow [AGENTS.md](AGENTS.md). The approved scope is in [docs/SPEC.md](docs/SPEC.md). The two calculators, spreadsheet engine and rules, must never share calculation code. Primary goal: spreadsheet on the left, working app on the right, with a proof that the numbers match.
