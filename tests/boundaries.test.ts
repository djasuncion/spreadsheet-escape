import { readdirSync, readFileSync } from 'node:fs';
import { ESLint } from 'eslint';
import { describe, expect, it } from 'vitest';

const eslint = new ESLint();

async function blocked(filePath: string, code: string): Promise<boolean> {
  const [result] = await eslint.lintText(code, { filePath });
  return (result?.messages ?? []).some((m) =>
    ['@typescript-eslint/no-restricted-imports', 'no-restricted-syntax'].includes(m.ruleId ?? ''),
  );
}

const FORBIDDEN: [string, string][] = [
  ['src/engine/x.ts', '../rules'],
  ['src/engine/x.ts', '../rules/evaluate'],
  ['src/engine/x.ts', '../../data/dev/expected/answers.json'],
  ['src/rules/x.ts', '../engine'],
  ['src/rules/x.ts', 'hyperformula'],
  ['src/rules/x.ts', 'hyperformula/es'],
  ['src/compare/x.ts', '../rules/evaluate'],
  ['src/compare/x.ts', '../engine'],
  ['src/rules/x.ts', '../score/x'],
  ['src/rules/x.ts', '../pipeline/verify'],
  ['src/rules/x.ts', '../extract/analyze'],
  ['src/engine/x.ts', '../app/quotes'],
  ['src/engine/x.ts', '../pipeline/verify'],
  ['src/compare/x.ts', '../pipeline/verify'],
  ['src/shared/x.ts', '../score/report'],
  ['src/extract/x.ts', '../../data/dev/expected/planted.json'],
  ['src/pipeline/x.ts', '../../data/dev/expected/planted.json'],
  ['src/ui/x.ts', '../../data/dev/expected/planted.json'],
  ['scripts/explain.ts', '../data/dev/expected/planted.json'],
  ['scripts/explain.ts', '../eval/holdout/expected/planted.json'],
  ['scripts/extract.ts', '../data/dev/expected/answers.json'],
  ['scripts/holdout.ts', '../eval/holdout/expected/answers.json'],
];

describe('import boundaries', () => {
  it.each(FORBIDDEN)('%s cannot import %s', async (file, target) => {
    expect(await blocked(file, `import a from '${target}';\nconsole.log(a);\n`)).toBe(true);
    expect(await blocked(file, `export * from '${target}';\n`)).toBe(true);
    expect(await blocked(file, `void import('${target}');\n`)).toBe(true);
  });

  it('blocks computed dynamic imports', async () => {
    expect(await blocked('src/rules/x.ts', "const p = '../engine';\nvoid import(p);\n")).toBe(true);
  });

  it.each([
    ['src/compare/x.ts', '../shared/value'],
    ['src/rules/x.ts', '../shared/value'],
    ['src/ui/x.ts', '../rules/evaluate'],
    ['scripts/score.ts', '../data/dev/expected/planted.json'],
  ])('%s may import %s', async (file, target) => {
    expect(await blocked(file, `import a from '${target}';\nconsole.log(a);\n`)).toBe(false);
  });
});

// Lint cannot see file reads, so source text that names answer files is checked as well.
describe('file reads', () => {
  const list = (dir: string): string[] =>
    readdirSync(dir, { withFileTypes: true }).flatMap((e) =>
      e.isDirectory() ? list(`${dir}/${e.name}`) : [`${dir}/${e.name}`],
    );
  const files = [...list('src'), ...list('scripts')].filter((f) => /\.(ts|tsx|ps1)$/.test(f));
  const mayReadAnswers = /^(src\/score\/|scripts\/(score|workbook|excel)\.)/;

  it('only scoring and generators name the answer key', () => {
    const offenders = files.filter(
      (f) => !mayReadAnswers.test(f) && /planted\.json/.test(readFileSync(f, 'utf8')),
    );
    expect(offenders).toEqual([]);
  });

  it('the pipeline does not name the expected folder', () => {
    const offenders = files.filter(
      (f) =>
        !mayReadAnswers.test(f) &&
        /^(src\/(engine|rules|extract|pipeline)\/|scripts\/)/.test(f) &&
        /expected\/|['"`]expected['"`]/.test(readFileSync(f, 'utf8')),
    );
    expect(offenders).toEqual([]);
  });

  it('only the score and holdout commands name the holdout', () => {
    const offenders = files.filter(
      (f) => !/^scripts\/(score|holdout)\.ts$/.test(f) && /eval\/holdout/.test(readFileSync(f, 'utf8')),
    );
    expect(offenders).toEqual([]);
  });
});
