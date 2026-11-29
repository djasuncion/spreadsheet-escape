import { expandRef } from '../shared/cells';
import type { Workbook } from '../shared/types';

const REFERENCE = /(?:([A-Za-z][A-Za-z0-9_]*)!)?\$?\b([A-Z]{1,3})\$?([1-9]\d*)(?::\$?([A-Z]{1,3})\$?([1-9]\d*))?(?![\w(])/g;

/** Cells a formula reads, with ranges expanded. Text in quotes is ignored. */
export function dependencies(formula: string, sheet: string): string[] {
  const found = new Set<string>();
  for (const m of formula.replace(/"[^"]*"/g, '""').matchAll(REFERENCE)) {
    const [, other, col, row, endCol, endRow] = m;
    const ref = `${other ?? sheet}!${col}${row}${endCol ? `:${endCol}${endRow}` : ''}`;
    for (const cell of expandRef(ref) ?? []) found.add(cell);
  }
  return [...found];
}

export type Finding = {
  kind: 'number-in-formula' | 'number-stored-as-text' | 'hidden-row' | 'hidden-column' | 'hidden-sheet';
  ref: string;
  detail: string;
};

export type Analysis = { graph: Record<string, string[]>; findings: Finding[] };

export function analyze(workbook: Workbook): Analysis {
  const graph: Analysis['graph'] = {};
  const findings: Finding[] = [];
  for (const sheet of workbook.sheets) {
    if (sheet.hidden) findings.push({ kind: 'hidden-sheet', ref: sheet.name, detail: 'Sheet is hidden' });
    for (const row of sheet.hiddenRows) {
      findings.push({ kind: 'hidden-row', ref: `${sheet.name}!${row}`, detail: `Row ${row} is hidden` });
    }
    for (const column of sheet.hiddenColumns ?? []) {
      findings.push({ kind: 'hidden-column', ref: `${sheet.name}!${column}`, detail: `Column ${column} is hidden` });
    }
    for (const [address, cell] of Object.entries(sheet.cells)) {
      const ref = `${sheet.name}!${address}`;
      if (cell.formula !== undefined) {
        graph[ref] = dependencies(cell.formula, sheet.name);
        const bare = cell.formula.replace(/"[^"]*"/g, '""').replace(REFERENCE, ' ');
        const numbers = (bare.match(/\d+(\.\d+)?/g) ?? []).filter((n) => !['0', '1', '2', '100'].includes(n));
        if (numbers.length > 0) {
          findings.push({ kind: 'number-in-formula', ref, detail: `Typed numbers: ${numbers.join(', ')}` });
        }
      } else if (typeof cell.value === 'string' && /^\s*-?\d+(\.\d+)?\s*$/.test(cell.value)) {
        findings.push({ kind: 'number-stored-as-text', ref, detail: `Text "${cell.value}"` });
      }
    }
  }
  return { graph, findings };
}
