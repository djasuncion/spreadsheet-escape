import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createEngine } from '../src/engine/engine';
import { analyze, dependencies } from '../src/extract/analyze';
import ExcelJS from 'exceljs';
import { fromExcelJs, readWorkbook, shiftFormula } from '../src/extract/read';
import { applyPatches, columnLetters, columnNumber, expandRef, isoToSerial, serialToIso } from '../src/shared/cells';
import type { Case, Contract } from '../src/shared/types';

const workbook = await readWorkbook('data/dev/workbook.xlsx');
const contract: Contract = JSON.parse(readFileSync('data/dev/contract.json', 'utf8'));
const cases: Case[] = JSON.parse(readFileSync('data/dev/cases.json', 'utf8'));

describe('cell helpers', () => {
  it('converts columns, ranges and dates', () => {
    expect([columnNumber('AB'), columnLetters(28), columnLetters(26)]).toEqual([28, 'AB', 'Z']);
    expect(expandRef('Rates!$B$3:C4')).toEqual(['Rates!B3', 'Rates!C3', 'Rates!B4', 'Rates!C4']);
    expect(expandRef('nonsense')).toBeNull();
    expect(expandRef('Rates!C4:B3')).toBeNull();
    expect(expandRef('Rates!A1:ZZZ99999999')).toBeNull();
    expect(isoToSerial('2026-01-01')).toBe(46023);
    expect(serialToIso(46023)).toBe('2026-01-01');
  });

  it('patches without changing the original, and rejects unknown cells', () => {
    const patched = applyPatches(workbook, [{ cell: 'Settings!B15', value: 18 }]);
    const fee = (w: typeof workbook) => w.sheets.find((s) => s.name === 'Settings')?.cells.B15?.value;
    expect([fee(workbook), fee(patched)]).toEqual([15, 18]);
    expect(fee(applyPatches(workbook, [{ cell: 'Settings!$B$15', value: 19 }]))).toBe(19);
    expect(() => applyPatches(workbook, [{ cell: 'Nope!A1' }])).toThrow('Unknown patch cell');
  });
});

describe('extract', () => {
  it('reads the five sheets, formulas and the hidden row', () => {
    expect(workbook.sheets.map((s) => s.name)).toEqual(['Quote', 'Lanes', 'Rates', 'Customers', 'Settings']);
    const analysis = analyze(workbook);
    expect(analysis.findings.filter((f) => f.kind === 'hidden-row').map((f) => f.ref)).toEqual(['Customers!3']);
    expect(analysis.graph['Quote!H8']).toEqual(['Quote!H4', 'Quote!H5', 'Quote!H6', 'Quote!H7']);
  });

  it('reads filled-down formulas, names, hidden columns, validations and comments', async () => {
    const made = new ExcelJS.Workbook();
    const sheet = made.addWorksheet('S');
    sheet.getCell('A1').value = 1;
    sheet.getCell('A2').value = 2;
    sheet.fillFormula('B1:B2', 'A1*2');
    sheet.getCell('C1').note = 'ask first';
    sheet.getCell('C1').value = 'x';
    sheet.getCell('D1').dataValidation = { type: 'list', formulae: ['"a,b"'] };
    sheet.getCell('E1').value = 5;
    sheet.getColumn('E').hidden = true;
    made.definedNames.add('S!$A$1', 'Rate');
    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(await made.xlsx.writeBuffer());
    const read = fromExcelJs(copy);
    expect(read.sheets[0]?.cells.B2).toEqual({ formula: 'A2*2' });
    expect(read.sheets[0]?.comments?.C1).toBe('ask first');
    expect(read.sheets[0]?.validations?.D1).toContain('list');
    expect(read.sheets[0]?.hiddenColumns).toEqual(['E']);
    expect(read.names?.[0]?.name).toBe('Rate');
  });

  it('shifts filled-down formulas without touching quoted text, sheet names or function names', async () => {
    expect(shiftFormula('IF(A1="Q4",1,0)', 1, 0)).toBe('IF(A2="Q4",1,0)');
    expect(shiftFormula("'Q1'!A1+Sheet1!B2", 1, 1)).toBe("'Q1'!B2+Sheet1!C3");
    expect(shiftFormula('LOG10($A$1)+$B2+C$3+SUM(D4:E5)', 2, 1)).toBe('LOG10($A$1)+$B4+D$3+SUM(E6:F7)');
    const made = new ExcelJS.Workbook();
    const sheet = made.addWorksheet('S');
    sheet.fillFormula('B1:B2', 'IF(A1="Q4",1,0)');
    const copy = new ExcelJS.Workbook();
    await copy.xlsx.load(await made.xlsx.writeBuffer());
    expect(fromExcelJs(copy).sheets[0]?.cells.B2).toEqual({ formula: 'IF(A2="Q4",1,0)' });
  });

  it('expands ranges and ignores quoted text and function names', () => {
    expect(dependencies('IF(A1="B2",SUM($C$1:C2),LOG10(Rates!D4))', 'Quote')).toEqual([
      'Quote!A1',
      'Quote!C1',
      'Quote!C2',
      'Rates!D4',
    ]);
  });
});

describe('dev cases', () => {
  it('sit on both sides of the cube limit and each approval threshold', () => {
    const engine = createEngine(workbook, contract);
    const values = cases.map((c) => {
      engine.setInputs(c.inputs);
      return ['E4', 'H8', 'H9'].map((cell) => Number(engine.read(`Quote!${cell}`)));
    });
    engine.dispose();
    const near = (column: number, limit: number, within: number) => {
      const close = values.map((v) => v[column]! - limit).filter((d) => Math.abs(d) <= within);
      return [close.some((d) => d < 0), close.some((d) => d >= 0)];
    };
    for (const [column, limit] of [[0, 130_000], [1, 2500], [1, 6000]] as const) {
      expect(values.some((v) => v[column] === limit), `exactly ${limit}`).toBe(true);
    }
    expect(near(0, 130_000, 500)).toEqual([true, true]);
    expect(near(1, 2500, 2)).toEqual([true, true]);
    expect(near(1, 6000, 5)).toEqual([true, true]);
    expect(near(2, 18, 0.1)).toEqual([true, true]);
    expect(near(2, 10, 0.5)).toEqual([true, true]);
  }, 60_000);
});

describe('engine on the dev workbook', () => {
  it('rounds from 15 significant digits and numbers weekdays correctly', () => {
    const formulas = [
      'ROUND(1.005,2)', 'ROUND(1165*0.221,2)', 'ROUND(-2.5,0)', 'ROUND(1234.5,-2)', 'ROUND(0.004,2)', 'ROUND(0.005,2)',
      'ROUNDUP(0.1*3*10,0)', 'ROUNDUP(1.001,0)', 'ROUNDUP(0.0001,2)', 'ROUNDDOWN(4.35*100,0)', 'ROUNDDOWN(-2.9,0)',
      'ROUND(7,2)', 'WEEKDAY(46137,2)', 'WEEKDAY(46027,2)',
    ];
    const cells = Object.fromEntries(formulas.map((formula, i) => [`A${i + 1}`, { formula }]));
    const engine = createEngine(
      { sheets: [{ name: 'S', hidden: false, hiddenRows: [], cells }] },
      { inputs: {}, outputs: {} },
    );
    expect(formulas.map((_, i) => engine.read(`S!A${i + 1}`))).toEqual([
      1.01, 257.47, -3, 1200, 0, 0.01, 3, 2, 0.01, 435, -2, 7, 6, 1,
    ]);
    engine.dispose();
  });

  it('prices every case without a workbook error or missing output', () => {
    const engine = createEngine(workbook, contract);
    const bad = cases.filter((c) => {
      engine.setInputs(c.inputs);
      return Object.values(engine.outputs()).some((v) => v === null || typeof v === 'object');
    });
    engine.dispose();
    expect(cases).toHaveLength(1000);
    expect(bad.map((c) => c.id)).toEqual([]);
  }, 60_000);

  it('reports Excel error values and refuses missing inputs and unknown cells', () => {
    const broken = applyPatches(workbook, [{ cell: 'Quote!E8', formula: '1/0' }]);
    const engine = createEngine(broken, contract);
    engine.setInputs(cases[0]!.inputs);
    expect(engine.read('Quote!E8')).toEqual({ error: '#DIV/0!' });
    expect(() => engine.setInputs({})).toThrow('Missing input');
    expect(() => engine.read('Nope!A1')).toThrow('Unknown cell');
    engine.dispose();
  });
});
