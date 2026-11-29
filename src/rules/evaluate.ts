// The right side: runs confirmed rules. It never reads formulas and shares no calculation code with the engine.
import { expandRef, isoToSerial, parseAddress } from '../shared/cells';
import type { Case, CellValue, Contract, ErrorValue, Workbook } from '../shared/types';
import type { Expr, Rule } from './schema';

type Scalar = number | string | boolean | null;

class SheetError extends Error {
  constructor(readonly code: string) {
    super(code);
  }
}
export class MissingRule extends Error {
  constructor(readonly cell: string) {
    super(`No confirmed rule for ${cell}`);
  }
}

function toNumber(value: Scalar): number {
  if (value === null) return 0;
  if (typeof value === 'number') return value;
  if (typeof value === 'boolean') return value ? 1 : 0;
  const parsed = value.trim() === '' ? Number.NaN : Number(value);
  if (Number.isNaN(parsed)) throw new SheetError('#VALUE!');
  return parsed;
}

function toBoolean(value: Scalar): boolean {
  if (typeof value === 'string') throw new SheetError('#VALUE!');
  return Boolean(value);
}

/** Half away from zero, after trimming binary noise to 15 significant digits as spreadsheets do. */
export function roundTo(value: number, digits: number, mode: 'nearest' | 'up' | 'down'): number {
  const factor = 10 ** digits;
  const scaled = Number((Math.abs(value) * factor).toPrecision(15));
  const whole = mode === 'up' ? Math.ceil(scaled) : mode === 'down' ? Math.floor(scaled) : Math.round(scaled);
  return (Math.sign(value) * whole) / factor || 0;
}

const rank = (v: Scalar) => (typeof v === 'number' || v === null ? 0 : typeof v === 'string' ? 1 : 2);

/** Spreadsheet ordering: numbers, then text (ignoring case), then booleans. */
function order(a: Scalar, b: Scalar): number {
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === 'string' && typeof b === 'string') {
    const [x, y] = [a.toLowerCase(), b.toLowerCase()];
    return x < y ? -1 : x > y ? 1 : 0;
  }
  return Number(a ?? 0) - Number(b ?? 0);
}

export type RuleResult =
  | { ok: true; outputs: Record<string, CellValue>; read: (cell: string) => CellValue }
  | { ok: false; missing: string };

export function createRuleApp(workbook: Workbook, contract: Contract, rules: Rule[]) {
  const byTarget = new Map(rules.map((r) => [r.target.replaceAll('$', ''), r]));
  if (byTarget.size !== rules.length) throw new Error('Two rules have the same target');
  const inputCells = new Map(
    Object.entries(contract.inputs).map(([id, s]) => [`${s.sheet}!${s.cell}`, { id, type: s.type }]),
  );

  return function price(inputs: Case['inputs']) {
    const memo = new Map<string, Scalar | SheetError>();
    const active = new Set<string>();

    const cellValue = (ref: string): Scalar => {
      const known = memo.get(ref);
      if (known instanceof SheetError) throw known;
      if (known !== undefined) return known;

      const input = inputCells.get(ref);
      if (input) {
        const raw = inputs[input.id];
        if (raw === undefined) throw new Error(`Missing input ${input.id}`);
        return input.type === 'date' ? isoToSerial(String(raw)) : raw;
      }
      const rule = byTarget.get(ref);
      if (!rule) {
        const at = parseAddress(ref);
        const sheet = workbook.sheets.find((s) => s.name === at?.sheet);
        if (!sheet) throw new SheetError('#REF!');
        const cell = sheet.cells[ref.slice(ref.indexOf('!') + 1)];
        // Fixed values come from the extract. A calculated cell needs a confirmed rule.
        if (cell?.formula !== undefined) throw new MissingRule(ref);
        return cell?.value ?? null;
      }
      if (active.has(ref)) throw new SheetError('#CYCLE!');
      active.add(ref);
      try {
        const value = run(rule.expr);
        if (typeof value === 'number' && !Number.isFinite(value)) throw new SheetError('#NUM!');
        memo.set(ref, value);
        return value;
      } catch (error) {
        if (error instanceof SheetError) memo.set(ref, error);
        throw error;
      } finally {
        active.delete(ref);
      }
    };

    const cellsOf = (range: string): string[] => {
      const cells = expandRef(range);
      if (!cells) throw new SheetError('#REF!');
      return cells;
    };

    /** In SUM, MIN and MAX, text and booleans read from cells are ignored. */
    const numbers = (args: Expr[]): number[] =>
      args.flatMap((arg) => {
        if (arg.op !== 'ref' && arg.op !== 'range') return [toNumber(run(arg))];
        const cells = arg.op === 'ref' ? [arg.cell.replaceAll('$', '')] : cellsOf(arg.range);
        return cells.map(cellValue).filter((v): v is number => typeof v === 'number');
      });

    const run = (e: Expr): Scalar => {
      switch (e.op) {
        case 'value':
          return e.value;
        case 'ref':
          return cellValue(e.cell.replaceAll('$', ''));
        case 'range':
          throw new SheetError('#VALUE!');
        case 'add':
          return e.args.reduce((total, a) => total + toNumber(run(a)), 0);
        case 'mul':
          return e.args.reduce((total, a) => total * toNumber(run(a)), 1);
        case 'sum':
          return numbers(e.args).reduce((total, n) => total + n, 0);
        case 'min':
        case 'max': {
          const found = numbers(e.args);
          return found.length === 0 ? 0 : Math[e.op](...found);
        }
        case 'and':
          return e.args.map((a) => toBoolean(run(a))).every(Boolean);
        case 'or':
          return e.args.map((a) => toBoolean(run(a))).some(Boolean);
        case 'concat':
          return e.args
            .map((a) => {
              const part = run(a);
              return typeof part === 'boolean' ? String(part).toUpperCase() : String(part ?? '');
            })
            .join('');
        case 'sub':
          return toNumber(run(e.left)) - toNumber(run(e.right));
        case 'div': {
          const left = toNumber(run(e.left));
          const right = toNumber(run(e.right));
          if (right === 0) throw new SheetError('#DIV/0!');
          return left / right;
        }
        case 'eq':
          return order(run(e.left), run(e.right)) === 0;
        case 'ne':
          return order(run(e.left), run(e.right)) !== 0;
        case 'gt':
          return order(run(e.left), run(e.right)) > 0;
        case 'gte':
          return order(run(e.left), run(e.right)) >= 0;
        case 'lt':
          return order(run(e.left), run(e.right)) < 0;
        case 'lte':
          return order(run(e.left), run(e.right)) <= 0;
        case 'not':
          return !toBoolean(run(e.arg));
        case 'if':
          return toBoolean(run(e.test)) ? run(e.then) : run(e.else);
        case 'ifError':
          try {
            return run(e.value);
          } catch (error) {
            if (error instanceof SheetError && error.code !== '#CYCLE!') return run(e.fallback);
            throw error;
          }
        case 'round':
          return roundTo(toNumber(run(e.value)), e.digits, e.mode);
        case 'position': {
          const key = run(e.key);
          const values = cellsOf(e.keys).map(cellValue);
          let found = -1;
          for (let i = 0; i < values.length; i += 1) {
            const value = values[i] as Scalar;
            if (value === null || rank(value) !== rank(key)) continue;
            const difference = order(value, key);
            if (e.mode === 'exact' && difference === 0) return i + 1;
            if (e.mode === 'atMost') {
              if (difference > 0) break;
              found = i;
            }
          }
          if (found < 0) throw new SheetError('#N/A');
          return found + 1;
        }
        case 'pick': {
          const cells = cellsOf(e.range);
          const first = parseAddress(cells[0] as string);
          const last = parseAddress(cells[cells.length - 1] as string);
          const row = toNumber(run(e.row));
          const column = toNumber(run(e.column));
          const width = (last?.col ?? 0) - (first?.col ?? 0) + 1;
          const height = cells.length / width;
          if (!Number.isInteger(row) || !Number.isInteger(column) || row < 1 || column < 1) {
            throw new SheetError('#VALUE!');
          }
          if (row > height || column > width) throw new SheetError('#REF!');
          return cellValue(cells[(row - 1) * width + column - 1] as string);
        }
        case 'weekday': {
          // 1 is Monday. Serial 46027 (2026-01-05) was a Monday.
          return ((((Math.floor(toNumber(run(e.date))) - 46027) % 7) + 7) % 7) + 1;
        }
      }
    };

    const safe = (ref: string): CellValue => {
      try {
        return cellValue(ref);
      } catch (error) {
        if (error instanceof SheetError) return { error: error.code } satisfies ErrorValue;
        throw error;
      }
    };

    try {
      const outputs = Object.fromEntries(
        Object.entries(contract.outputs).map(([id, s]) => {
          const ref = `${s.sheet}!${s.cell}`;
          if (!byTarget.has(ref)) throw new MissingRule(ref);
          return [id, safe(ref)];
        }),
      );
      return { ok: true, outputs, read: safe } satisfies RuleResult;
    } catch (error) {
      // No number is given when a needed rule is absent.
      if (error instanceof MissingRule) return { ok: false, missing: error.cell } satisfies RuleResult;
      throw error;
    }
  };
}
