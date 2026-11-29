import tseslint from 'typescript-eslint';

const RULES = '(^|/)rules(/|$)';
const ENGINE = '(^|/)engine(/|$)';
const HYPERFORMULA = '^hyperformula(/|$)';
const ANSWER_KEY = 'planted';
const EXPECTED = '(^|/)expected(/|$)';
// These folders may use a calculator, so neither calculator may go through them.
const HIGHER = '(^|/)(app|extract|pipeline|score|ui)(/|$)';

// One block per folder: when two blocks match a file, the later one replaces the earlier rule options.
const forbid = (files, patterns, ignores = []) => ({
  files,
  ignores,
  rules: {
    'no-restricted-imports': 'off',
    '@typescript-eslint/no-restricted-imports': [
      'error',
      { patterns: patterns.map((regex) => ({ regex, message: 'Blocked by SPEC section 11.' })) },
    ],
    'no-restricted-syntax': [
      'error',
      ...patterns.map((regex) => ({
        selector: `ImportExpression[source.value=/${regex.replaceAll('/', '\\/')}/]`,
        message: 'Blocked by SPEC section 11.',
      })),
      {
        selector: "ImportExpression:not([source.type='Literal'])",
        message: 'Use a literal path so import rules can check it.',
      },
    ],
  },
});

const ANSWER_READERS = ['scripts/{score,workbook,excel}.ts'];

export default tseslint.config(
  { ignores: ['dist', 'coverage', '.claude', 'playwright-report', 'test-results'] },
  ...tseslint.configs.recommended,
  forbid(['src/{app,ui}/**', 'src/*.{ts,tsx}'], [ANSWER_KEY]),
  // Shared modules must not become a bridge between the two calculators.
  forbid(['src/compare/**', 'src/shared/**'], [ANSWER_KEY, RULES, ENGINE, HYPERFORMULA, HIGHER]),
  forbid(['src/engine/**'], [RULES, EXPECTED, ANSWER_KEY, HIGHER]),
  forbid(['src/rules/**'], [ENGINE, HYPERFORMULA, EXPECTED, ANSWER_KEY, HIGHER]),
  forbid(['src/{extract,pipeline}/**'], [EXPECTED, ANSWER_KEY]),
  forbid(['scripts/**'], [EXPECTED, ANSWER_KEY], ANSWER_READERS),
);
