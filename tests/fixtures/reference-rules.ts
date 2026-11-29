// Hand-written test fixture: the dev workbook with every error kept. It is never part of an AI prompt
// and never scored. Its only job is to test the rule evaluator against the engine.
import type { Expr, Rule } from '../../src/rules/schema';

const full = (cell: string) => (cell.includes('!') ? cell : `Quote!${cell}`);
const v = (value: number | string | boolean): Expr => ({ op: 'value', value });
const r = (cell: string): Expr => ({ op: 'ref', cell: full(cell) });
const many = (op: 'add' | 'mul' | 'sum' | 'min' | 'max' | 'and' | 'or' | 'concat', ...args: Expr[]): Expr => ({ op, args });
const two = (op: 'sub' | 'div' | 'eq' | 'gt' | 'gte' | 'lt', left: Expr, right: Expr): Expr => ({ op, left, right });
const when = (test: Expr, then: Expr, otherwise: Expr): Expr => ({ op: 'if', test, then, else: otherwise });
const cents = (value: Expr, digits = 2): Expr => ({ op: 'round', mode: 'nearest', value, digits });
const pick = (range: string, row: Expr, column: Expr = v(1)): Expr => ({ op: 'pick', range, row, column });
const lookup = (key: Expr, keys: string, results: string, mode: 'exact' | 'atMost' = 'exact'): Expr =>
  pick(results, { op: 'position', mode, key, keys });
const setting = (row: number) => r(`Settings!B${row}`);
const hundredweight = two('div', r('H3'), v(100));
const rates = 'Rates!B3:F7';
const customer = (column: string) => lookup(r('B3'), 'Customers!A2:A12', `Customers!${column}2:${column}12`);
const tierDiscount = lookup(r('E18'), 'Customers!H2:H4', 'Customers!I2:I4', 'atMost');

const expressions: Record<string, Expr> = {
  E3: {
    op: 'ifError',
    value: lookup(many('concat', r('B4'), v('-'), r('B5')), 'Lanes!A2:A18', 'Lanes!D2:D18'),
    fallback: v(3),
  },
  E4: many('mul', r('B9'), r('B10'), r('B11'), r('B7')),
  E5: { op: 'round', mode: 'up', value: two('div', r('E4'), setting(19)), digits: 0 },
  H3: when(
    two('eq', r('B3'), v('Quillon Paper')),
    r('B8'),
    when(two('gt', r('E4'), setting(20)), many('max', r('B8'), r('E5')), r('B8')),
  ),
  E6: { op: 'position', mode: 'atMost', key: two('sub', r('H3'), v(1)), keys: 'Rates!B2:F2' },
  E7: pick(rates, r('E3'), r('E6')),
  E8: many('mul', hundredweight, r('E7')),
  E9: when(
    two('lt', r('E6'), v(5)),
    many(
      'mul',
      two('div', pick('Rates!B2:F2', v(1), many('add', r('E6'), v(1))), v(100)),
      pick(rates, r('E3'), many('add', r('E6'), v(1))),
    ),
    r('E8'),
  ),
  E10: many('min', r('E8'), r('E9')),
  E11: pick('Rates!G3:G7', r('E3')),
  H4: cents(
    many(
      'max',
      r('E10'),
      r('E11'),
      when(many('and', r('B13'), two('eq', r('E3'), v(5))), many('add', r('E11'), v(15)), v(0)),
    ),
  ),
  E12: lookup(r('B6'), 'Settings!A3:A8', 'Settings!B3:B8', 'atMost'),
  E13: when(two('eq', r('E3'), v(1)), two('div', r('E12'), v(2)), r('E12')),
  H5: cents(many('mul', r('H4'), r('E13'))),
  E14: when(many('and', r('B12'), two('lt', r('H3'), v(5000))), setting(13), v(0)),
  E15: when(r('B13'), setting(13), v(0)),
  E16: many('mul', many('max', v(0), two('sub', r('B7'), v(4))), setting(15)),
  E17: when(two('gt', r('B14'), v(5000)), many('mul', two('sub', r('B14'), v(5000)), setting(16)), v(0)),
  H6: cents(many('add', many('sum', { op: 'range', range: 'Quote!E14:E17' }), r('E14'))),
  E18: customer('B'),
  E19: when(
    two('gt', { op: 'weekday', date: r('B6') }, v(5)),
    v(0),
    when(two('eq', customer('D'), v('FLAT12')), many('max', v(0.12), tierDiscount), tierDiscount),
  ),
  H7: cents(many('mul', r('H4'), r('E19'))),
  H8: cents(two('sub', many('add', r('H4'), r('H5'), r('H6')), r('H7'))),
  E20: customer('E'),
  E21: many(
    'add',
    many('mul', hundredweight, pick('Rates!H3:H7', r('E3')), many('add', v(1), r('E13'))),
    r('E16'),
    many('mul', r('E17'), v(0.5)),
  ),
  H9: many('mul', two('div', two('sub', r('H8'), r('E21')), r('H8')), v(100)),
  H10: when(
    many('or', two('eq', r('E20'), v('Y')), two('gte', r('H8'), setting(23)), two('lt', r('H9'), setting(24))),
    v('Owner'),
    when(many('or', two('gte', r('H8'), setting(21)), two('lt', r('H9'), setting(22))), v('Manager'), v('None')),
  ),
};

// The rate table is also calculated: zone row, then each break from the one before it.
const columns = ['B', 'C', 'D', 'E', 'F'];
for (const row of [3, 4, 5, 6, 7]) {
  for (let i = 1; i < columns.length; i += 1) {
    expressions[`Rates!${columns[i]}${row}`] =
      row === 4 && columns[i] === 'E'
        ? v(25.1)
        : cents(many('mul', r(`Rates!${columns[i - 1]}${row}`), v(row === 6 ? 0.85 : 0.9)));
  }
}
delete expressions['Rates!E4'];

export const referenceRules: Rule[] = Object.entries(expressions).map(([cell, expr]) => ({
  id: full(cell),
  title: full(cell),
  explanation: 'Test fixture',
  cells: [full(cell)],
  quotes: [{ cell: full(cell), text: 'fixture' }],
  target: full(cell),
  expr,
}));
