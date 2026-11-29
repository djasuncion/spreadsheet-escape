import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { compareOutputs, firstDifferingCell, sameValue } from '../src/compare/compare';
import { createEngine } from '../src/engine/engine';
import { analyze } from '../src/extract/analyze';
import { readWorkbook } from '../src/extract/read';
import { createRuleApp, roundTo } from '../src/rules/evaluate';
import { exprSchema, ruleSchema, type Expr, type Rule } from '../src/rules/schema';
import type { Case, CellValue, Contract, Workbook } from '../src/shared/types';
import { referenceRules } from './fixtures/reference-rules';

const workbook = await readWorkbook('data/dev/workbook.xlsx');
const contract: Contract = JSON.parse(readFileSync('data/dev/contract.json', 'utf8'));
const cases: Case[] = JSON.parse(readFileSync('data/dev/cases.json', 'utf8'));

const engine = createEngine(workbook, contract);
const engineOutputs = cases.map((c) => {
  engine.setInputs(c.inputs);
  return engine.outputs();
});

function mismatches(rules: Rule[], book: Workbook = workbook): string[] {
  const app = createRuleApp(book, contract, rules);
  return cases.flatMap((c, i) => {
    const result = app(c.inputs);
    if (!result.ok) throw new Error(`No price: no rule for ${result.missing}`);
    return compareOutputs(contract, engineOutputs[i]!, result.outputs).length === 0 ? [] : [c.id];
  });
}

describe('rules against the engine', () => {
  it('the fixture rules are valid and match the engine on all 1,000 cases', () => {
    for (const rule of referenceRules) expect(ruleSchema.safeParse(rule).success, rule.id).toBe(true);
    expect(mismatches(referenceRules)).toEqual([]);
  }, 60_000);

  it('gives no number and names the cell when a needed rule is missing', () => {
    for (const cell of ['Quote!E13', 'Quote!H8', 'Rates!D3']) {
      const app = createRuleApp(workbook, contract, referenceRules.filter((r) => r.target !== cell));
      const results = cases.slice(0, 200).map((c) => app(c.inputs));
      expect(results).toContainEqual({ ok: false, missing: cell });
    }
  });

  const swap = (target: string, change: (expr: Expr) => Expr) =>
    referenceRules.map((r) => (r.target === target ? { ...r, expr: change(r.expr) } : r));
  const text = (target: string, from: string, to: string) =>
    swap(target, (expr) => {
      const before = JSON.stringify(expr);
      expect(before).toContain(from);
      return JSON.parse(before.replace(from, to)) as Expr;
    });

  // Proof of the proof: each single change must be reported.
  const changes: [string, string, string, string][] = [
    ['special customer', 'Quote!H3', 'Quillon Paper', 'Juniper Labs'],
    ['cube threshold test', 'Quote!H3', '"gt"', '"lt"'],
    ['dimensional divisor', 'Quote!E5', 'Settings!B19', 'Settings!B20'],
    ['next break charge', 'Quote!E10', '"min"', '"max"'],
    ['zone 5 surcharge', 'Quote!H4', '"value":15', '"value":16'],
    ['half fuel zone', 'Quote!E13', '"value":2', '"value":3'],
    ['liftgate limit', 'Quote!E14', '5000', '4000'],
    ['residential fee', 'Quote!E15', 'Settings!B13', 'Settings!B14'],
    ['free pallets', 'Quote!E16', '"value":4', '"value":3'],
    ['insurance start', 'Quote!E17', '"value":5000', '"value":5001'],
    ['double counted liftgate', 'Quote!H6', '"add"', '"max"'],
    ['weekend days', 'Quote!E19', '"value":5', '"value":6'],
    ['special deal rate', 'Quote!E19', '0.12', '0.13'],
    ['fuel table end', 'Quote!E12', 'Settings!B3:B8', 'Settings!B3:B9'],
    ['unknown lane zone', 'Quote!E3', '"value":3', '"value":2'],
    ['fuel rounding', 'Quote!H5', '"nearest"', '"up"'],
    ['carrier insurance share', 'Quote!E21', '0.5', '0.6'],
    ['owner total', 'Quote!H10', 'Settings!B23', 'Settings!B21'],
    ['manager margin', 'Quote!H10', 'Settings!B22', 'Settings!B19'],
    ['rate step', 'Rates!C3', '0.9', '0.91'],
    ['discount base', 'Quote!H7', 'Quote!H4', 'Quote!H5'],
  ];
  it.each(changes)('reports a changed %s', (_, target, from, to) => {
    let rules = text(target, from, to);
    // Extending the fuel table needs its key range extended too.
    if (to === 'Settings!B3:B9') {
      rules = rules.map((r) =>
        r.target === target ? { ...r, expr: JSON.parse(JSON.stringify(r.expr).replace('A3:A8', 'A3:A9')) as Expr } : r,
      );
    }
    expect(mismatches(rules).length).toBeGreaterThan(0);
  }, 60_000);

  it('cannot see the weight break boundary, because the next-break rule gives the same charge', () => {
    expect(mismatches(text('Quote!E6', '"value":1', '"value":0'))).toEqual([]);
  }, 60_000);

  it.each<[string, string, string, string]>([
    ['cube limit', 'Quote!H3', '"op":"gt"', '"op":"gte"'],
    ['Manager total', 'Quote!H10', '"op":"gte","left":{"op":"ref","cell":"Quote!H8"},"right":{"op":"ref","cell":"Settings!B21"}', '"op":"gt","left":{"op":"ref","cell":"Quote!H8"},"right":{"op":"ref","cell":"Settings!B21"}'],
    ['Owner total', 'Quote!H10', '"op":"gte","left":{"op":"ref","cell":"Quote!H8"},"right":{"op":"ref","cell":"Settings!B23"}', '"op":"gt","left":{"op":"ref","cell":"Quote!H8"},"right":{"op":"ref","cell":"Settings!B23"}'],
  ])('reports a wrong comparison at the %s', (_, target, from, to) => {
    expect(mismatches(text(target, from, to)).length).toBeGreaterThan(0);
  }, 60_000);

  it('reports a changed table value', () => {
    const changed: Workbook = structuredClone(workbook);
    changed.sheets.find((s) => s.name === 'Rates')!.cells.B3 = { value: 28.5 };
    expect(mismatches(referenceRules, changed).length).toBeGreaterThan(0);
  }, 60_000);
});

describe('evaluator operations', () => {
  const book: Workbook = {
    sheets: [
      { name: 'S', hidden: false, hiddenRows: [], cells: { A1: { value: 1 }, A2: { value: '7' }, A3: { value: 3 }, B1: { value: 'Ab' } } },
    ],
  };
  const calc = (expr: Expr): CellValue | undefined => {
    const result = createRuleApp(
      book,
      { inputs: {}, outputs: { out: { sheet: 'S', cell: 'Z1', type: 'number' } } },
      [{ ...referenceRules[0]!, target: 'S!Z1', expr }],
    )({});
    return result.ok ? result.outputs.out : undefined;
  };
  const n = (value: number | string | boolean): Expr => ({ op: 'value', value });
  const range: Expr = { op: 'range', range: 'S!A1:A3' };
  const bin = (op: 'sub' | 'div' | 'eq' | 'ne' | 'gt' | 'gte' | 'lt' | 'lte', a: Expr, b: Expr): Expr => ({ op, left: a, right: b });

  it.each<[string, Expr, CellValue]>([
    ['sum ignores text cells', { op: 'sum', args: [range] }, 4],
    ['min of cells', { op: 'min', args: [range] }, 1],
    ['max counts typed text', { op: 'max', args: [n('9'), range] }, 9],
    ['max of only text cells', { op: 'max', args: [{ op: 'ref', cell: 'S!A2' }] }, 0],
    ['add coerces text', { op: 'add', args: [{ op: 'ref', cell: 'S!A2' }, n(true)] }, 8],
    ['blank is zero', { op: 'add', args: [{ op: 'ref', cell: 'S!C9' }, n(2)] }, 2],
    ['mul', { op: 'mul', args: [n(3), n(4)] }, 12],
    ['bad number', { op: 'add', args: [n('x')] }, { error: '#VALUE!' }],
    ['divide by zero', bin('div', n(1), n(0)), { error: '#DIV/0!' }],
    ['divide', bin('div', n(9), n(3)), 3],
    ['subtract', bin('sub', n(9), n(3)), 6],
    ['text equality ignores case', bin('eq', { op: 'ref', cell: 'S!B1' }, n('ab')), true],
    ['not equal', bin('ne', n(1), n('1')), true],
    ['text sorts after numbers', bin('gt', n('1'), n(99)), true],
    ['gte', bin('gte', n(2), n(2)), true],
    ['lt text', bin('lt', n('a'), n('b')), true],
    ['lte', bin('lte', n(3), n(2)), false],
    ['and', { op: 'and', args: [n(true), n(0)] }, false],
    ['or', { op: 'or', args: [n(false), n(1)] }, true],
    ['not', { op: 'not', arg: n(false) }, true],
    ['text is not a boolean', { op: 'not', arg: n('x') }, { error: '#VALUE!' }],
    ['concat', { op: 'concat', args: [n('a'), n(1)] }, 'a1'],
    ['ifError', { op: 'ifError', value: bin('div', n(1), n(0)), fallback: n(5) }, 5],
    ['round up', { op: 'round', mode: 'up', value: n(1.001), digits: 0 }, 2],
    ['missing key', { op: 'position', mode: 'exact', key: n(2), keys: 'S!A1:A3' }, { error: '#N/A' }],
    ['below first key', { op: 'position', mode: 'atMost', key: n(0), keys: 'S!A1:A3' }, { error: '#N/A' }],
    ['pick past the end', { op: 'pick', range: 'S!A1:A3', row: n(4), column: n(1) }, { error: '#REF!' }],
    ['pick row zero', { op: 'pick', range: 'S!A1:A3', row: n(0), column: n(1) }, { error: '#VALUE!' }],
    ['bare range', range, { error: '#VALUE!' }],
    ['unknown sheet', { op: 'ref', cell: 'Q!A1' }, { error: '#REF!' }],
    ['cycle', { op: 'ref', cell: 'S!Z1' }, { error: '#CYCLE!' }],
    ['ifError keeps a cycle', { op: 'ifError', value: { op: 'ref', cell: 'S!Z1' }, fallback: n(3) }, { error: '#CYCLE!' }],
    ['boolean as text', { op: 'concat', args: [n(true)] }, 'TRUE'],
    ['infinity is not a result', { op: 'add', args: [n('Infinity')] }, { error: '#NUM!' }],
    ['Monday is 1', { op: 'weekday', date: n(46027) }, 1],
    ['Sunday is 7', { op: 'weekday', date: n(46026) }, 7],
  ])('%s', (_, expr, expected) => {
    expect(calc(expr)).toEqual(expected);
  });

  it('refuses two rules for one cell', () => {
    expect(() => createRuleApp(workbook, contract, [...referenceRules, referenceRules[0]!])).toThrow('same target');
  });

  it('rounds halves away from zero despite binary noise', () => {
    expect([roundTo(1.005, 2, 'nearest'), roundTo(-2.5, 0, 'nearest'), roundTo(2.679, 2, 'down')]).toEqual([1.01, -3, 2.67]);
  });

  it('rejects unknown operations, extra fields and oversized ranges', () => {
    expect(exprSchema.safeParse({ op: 'eval', code: '1' }).success).toBe(false);
    expect(exprSchema.safeParse({ op: 'value', value: 1, formula: 'x' }).success).toBe(false);
    expect(exprSchema.safeParse({ op: 'range', range: 'S!A1:A51' }).success).toBe(false);
    expect(ruleSchema.safeParse({ ...referenceRules[0], cells: Array(13).fill('S!A1') }).success).toBe(false);
  });
});

describe('compare', () => {
  it('requires exact cents, near-equal numbers, and the same error', () => {
    expect(sameValue('money', 10.1 + 0.2, 10.3)).toBe(true);
    expect(sameValue('money', 10.3, 10.31)).toBe(false);
    expect(sameValue('money', 10.304, 10.3)).toBe(false);
    expect(sameValue('number', 100, 100 + 1e-8)).toBe(true);
    expect(sameValue('number', 100, 100.001)).toBe(false);
    expect(sameValue('number', 5, '5')).toBe(false);
    expect(sameValue('text', 'Owner', 'owner')).toBe(false);
    expect(sameValue('money', { error: '#N/A' }, { error: '#N/A' })).toBe(true);
    expect(sameValue('money', { error: '#N/A' }, { error: '#REF!' })).toBe(false);
    expect(sameValue('money', undefined, undefined)).toBe(false);
    for (const type of ['money', 'number'] as const) {
      expect(sameValue(type, Infinity, 5)).toBe(false);
      expect(sameValue(type, 5, -Infinity)).toBe(false);
      expect(sameValue(type, Infinity, Infinity)).toBe(false);
      expect(sameValue(type, NaN, NaN)).toBe(false);
    }
  });

  it('treats a missing output as a mismatch', () => {
    expect(compareOutputs(contract, engineOutputs[0]!, {})).toHaveLength(8);
  });

  it('walks back to the first cell that differs', () => {
    const { graph } = analyze(workbook);
    const wrong = new Set(['Quote!E13', 'Quote!H5', 'Quote!H8']);
    expect(firstDifferingCell(graph, 'Quote!H8', (c) => !wrong.has(c))).toBe('Quote!E13');
  });
});
