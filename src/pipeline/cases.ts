import { isoToSerial, serialToIso } from '../shared/cells';
import { seeded } from '../shared/random';
import type { Case, Contract, InputValue } from '../shared/types';

/** Values where behavior is likely to change, per input id. Built from what the workbook shows. */
export type Boundaries = Record<string, InputValue[]>;

/**
 * About half of the cases take one or two inputs from the boundary lists.
 * The first cases walk through every option and boundary value so none is missed.
 */
export function generateCases(
  contract: Contract,
  boundaries: Boundaries,
  count: number,
  seed: number,
): Case[] {
  const random = seeded(seed);
  const pick = <T>(list: T[]): T => list[Math.floor(random() * list.length)] as T;
  const specs = Object.entries(contract.inputs);

  const anyValue = (id: string): InputValue => {
    const spec = contract.inputs[id];
    if (!spec) throw new Error(`Unknown input ${id}`);
    if (spec.type === 'boolean') return random() < 0.4;
    if (spec.type === 'text') return pick(spec.options ?? []);
    if (spec.type === 'date') {
      const min = isoToSerial(String(spec.min));
      const max = isoToSerial(String(spec.max));
      return serialToIso(min + Math.floor(random() * (max - min + 1)));
    }
    const min = Number(spec.min);
    const max = Number(spec.max);
    return min + Math.floor(random() * (max - min + 1));
  };

  const forced: [string, InputValue][] = [
    ...specs.flatMap(([id, spec]) =>
      (spec.type === 'boolean' ? [true, false] : (spec.options ?? [])).map(
        (value): [string, InputValue] => [id, value],
      ),
    ),
    ...Object.entries(boundaries).flatMap(([id, values]) =>
      values.map((value): [string, InputValue] => [id, value]),
    ),
  ];
  if (forced.length > count) throw new Error(`Need at least ${forced.length} cases`);

  const edged = Object.keys(boundaries);
  return Array.from({ length: count }, (_, index) => {
    const inputs = Object.fromEntries(specs.map(([id]) => [id, anyValue(id)]));
    const must = forced[index];
    if (must) inputs[must[0]] = must[1];
    else if (edged.length > 0 && random() < 0.5) {
      for (let i = 0; i < (random() < 0.5 ? 1 : 2); i += 1) {
        const id = pick(edged);
        inputs[id] = pick(boundaries[id] as InputValue[]);
      }
    }
    return { id: `case-${String(index + 1).padStart(4, '0')}`, inputs };
  });
}

export function boundaryShare(cases: Case[], boundaries: Boundaries): number {
  const onEdge = cases.filter((c) =>
    Object.entries(boundaries).some(([id, values]) => values.includes(c.inputs[id] as InputValue)),
  );
  return onEdge.length / cases.length;
}
