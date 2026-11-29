export type Measure = {
  set: 'dev' | 'holdout';
  name: string;
  status: 'PASS' | 'MISS' | 'NOT RUN';
  detail: string;
};

const NAMES = [
  'Engine matches Excel',
  'App matches Excel, errors kept',
  'App matches Excel, recommended choices and single fixes',
  'Planted rules found',
  'Planted errors found',
  'False alarms',
];

export function requiredMeasures(): Measure[] {
  return (['dev', 'holdout'] as const).flatMap((set) =>
    NAMES.filter((name) => set === 'dev' || !name.includes('recommended')).map(
      (name): Measure => ({ set, name, status: 'NOT RUN', detail: '' }),
    ),
  );
}

export function mergeMeasures(results: Measure[]): Measure[] {
  const required = requiredMeasures();
  const key = (m: Measure) => `${m.set}: ${m.name}`;
  const known = new Set(required.map(key));
  const seen = new Set<string>();
  for (const result of results) {
    if (!known.has(key(result))) throw new Error(`Unknown measure "${key(result)}"`);
    if (seen.has(key(result))) throw new Error(`Duplicate measure "${key(result)}"`);
    seen.add(key(result));
  }
  return required.map(
    (required) => results.find((r) => r.set === required.set && r.name === required.name) ?? required,
  );
}

export function passes(measures: Measure[], final: boolean): boolean {
  const complete = mergeMeasures(measures).length === measures.length;
  return complete && measures.every((m) => m.status === 'PASS' || (m.status === 'NOT RUN' && !final));
}
