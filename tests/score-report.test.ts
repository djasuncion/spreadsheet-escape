import { describe, expect, it } from 'vitest';
import { mergeMeasures, passes, requiredMeasures } from '../src/score/report';

const all = (status: 'PASS' | 'MISS') => requiredMeasures().map((m) => ({ ...m, status }));

describe('score report', () => {
  it('requires six dev and five holdout measures', () => {
    const measures = requiredMeasures();
    expect(measures.filter((m) => m.set === 'dev')).toHaveLength(6);
    expect(measures.filter((m) => m.set === 'holdout')).toHaveLength(5);
  });

  it('allows NOT RUN only before the final score', () => {
    expect(passes(mergeMeasures([]), false)).toBe(true);
    expect(passes(mergeMeasures([]), true)).toBe(false);
  });

  it('rejects unknown and duplicate results instead of dropping them', () => {
    const [first] = all('MISS');
    if (!first) throw new Error('no measures');
    expect(() => mergeMeasures([...all('PASS'), first])).toThrow('Duplicate');
    expect(() => mergeMeasures([{ ...first, name: 'Engine matches excel' }])).toThrow('Unknown');
  });

  it('fails when measures are missing altogether', () => {
    expect(passes([], false)).toBe(false);
    expect(passes(all('PASS').slice(1), true)).toBe(false);
  });

  it('fails on any miss, and on a result that was left out', () => {
    expect(passes(all('PASS'), true)).toBe(true);
    for (let i = 0; i < all('PASS').length; i += 1) {
      const missed = all('PASS').map((m, at) => (at === i ? { ...m, status: 'MISS' as const } : m));
      expect(passes(missed, false)).toBe(false);
      expect(passes(mergeMeasures(all('PASS').filter((_, at) => at !== i)), true)).toBe(false);
    }
  });
});
