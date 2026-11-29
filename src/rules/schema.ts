import { z } from 'zod';
import { expandRef } from '../shared/cells';

export const MAX_CITATIONS = 12;
export const MAX_RANGE_CELLS = 50;

export type Expr =
  | { op: 'value'; value: number | string | boolean }
  | { op: 'ref'; cell: string }
  | { op: 'range'; range: string }
  | { op: 'add' | 'mul' | 'sum' | 'min' | 'max' | 'and' | 'or' | 'concat'; args: Expr[] }
  | { op: 'sub' | 'div' | 'eq' | 'ne' | 'gt' | 'gte' | 'lt' | 'lte'; left: Expr; right: Expr }
  | { op: 'not'; arg: Expr }
  | { op: 'if'; test: Expr; then: Expr; else: Expr }
  | { op: 'ifError'; value: Expr; fallback: Expr }
  | { op: 'round'; mode: 'nearest' | 'up' | 'down'; value: Expr; digits: number }
  | { op: 'position'; mode: 'exact' | 'atMost'; key: Expr; keys: string }
  | { op: 'pick'; range: string; row: Expr; column: Expr }
  | { op: 'weekday'; date: Expr };

const isRange = (value: string) => {
  const cells = expandRef(value);
  return cells !== null && cells.length <= MAX_RANGE_CELLS;
};
const cellRef = z.string().refine((v) => !v.includes(':') && expandRef(v) !== null, 'not a cell reference');
const rangeRef = z.string().refine(isRange, `not a range of at most ${MAX_RANGE_CELLS} cells`);

export const exprSchema: z.ZodType<Expr> = z.lazy(() =>
  z.union([
    z.strictObject({ op: z.literal('value'), value: z.union([z.number(), z.string(), z.boolean()]) }),
    z.strictObject({ op: z.literal('ref'), cell: cellRef }),
    z.strictObject({ op: z.literal('range'), range: rangeRef }),
    z.strictObject({
      op: z.enum(['add', 'mul', 'sum', 'min', 'max', 'and', 'or', 'concat']),
      args: z.array(exprSchema).min(1),
    }),
    z.strictObject({
      op: z.enum(['sub', 'div', 'eq', 'ne', 'gt', 'gte', 'lt', 'lte']),
      left: exprSchema,
      right: exprSchema,
    }),
    z.strictObject({ op: z.literal('not'), arg: exprSchema }),
    z.strictObject({ op: z.literal('if'), test: exprSchema, then: exprSchema, else: exprSchema }),
    z.strictObject({ op: z.literal('ifError'), value: exprSchema, fallback: exprSchema }),
    z.strictObject({
      op: z.literal('round'),
      mode: z.enum(['nearest', 'up', 'down']),
      value: exprSchema,
      digits: z.number().int().min(0).max(10),
    }),
    z.strictObject({ op: z.literal('position'), mode: z.enum(['exact', 'atMost']), key: exprSchema, keys: rangeRef }),
    z.strictObject({ op: z.literal('pick'), range: rangeRef, row: exprSchema, column: exprSchema }),
    z.strictObject({ op: z.literal('weekday'), date: exprSchema }),
  ]),
);

export const quoteSchema = z.strictObject({ cell: z.string(), text: z.string().min(1) });
export const citationsSchema = z.array(rangeRef).min(1).max(MAX_CITATIONS);

export const ruleSchema = z.strictObject({
  id: z.string().min(1),
  title: z.string().min(1),
  explanation: z.string().min(1),
  cells: citationsSchema,
  quotes: z.array(quoteSchema).min(1),
  target: cellRef,
  expr: exprSchema,
});
export type Rule = z.infer<typeof ruleSchema>;
