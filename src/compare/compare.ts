import type { CellValue, Contract, OutputType } from '../shared/types';

export type Difference = { output: string; cell: string; left: CellValue | undefined; right: CellValue | undefined };

const TOLERANCE = 1e-9;

/** Money must agree in exact cents, other numbers within a tiny tolerance, everything else exactly. */
export function sameValue(type: OutputType, left: CellValue | undefined, right: CellValue | undefined): boolean {
  if (left === undefined || right === undefined || left === null || right === null) return false;
  if (typeof left === 'object' || typeof right === 'object') {
    return typeof left === 'object' && typeof right === 'object' && left.error === right.error;
  }
  if (type === 'text') return left === right;
  if (typeof left !== 'number' || typeof right !== 'number') return false;
  // A spreadsheet has no infinity, and the tolerance below would accept anything against it.
  if (!Number.isFinite(left) || !Number.isFinite(right)) return false;
  if (type === 'money') {
    // A fraction of a cent is a mismatch, not something to round away.
    const cents = (v: number) => (Math.abs(v * 100 - Math.round(v * 100)) < 1e-6 ? Math.round(v * 100) : v * 100);
    return cents(left) === cents(right);
  }
  return Math.abs(left - right) <= TOLERANCE * Math.max(1, Math.abs(left), Math.abs(right));
}

export function compareOutputs(
  contract: Contract,
  left: Record<string, CellValue>,
  right: Record<string, CellValue>,
): Difference[] {
  return Object.entries(contract.outputs)
    .filter(([id, spec]) => !sameValue(spec.type, left[id], right[id]))
    .map(([id, spec]) => ({ output: id, cell: `${spec.sheet}!${spec.cell}`, left: left[id], right: right[id] }));
}

/**
 * The earliest cell in calculation order that disagrees: one whose own inputs all agree.
 * `graph` lists what each calculated cell reads.
 */
export function firstDifferingCell(
  graph: Record<string, string[]>,
  from: string,
  agrees: (cell: string) => boolean,
): string {
  const seen = new Set<string>();
  let current = from;
  for (;;) {
    seen.add(current);
    const deeper = (graph[current] ?? []).find((cell) => cell in graph && !seen.has(cell) && !agrees(cell));
    if (!deeper) return current;
    current = deeper;
  }
}
