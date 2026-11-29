// These tests stand in for the person by writing made-up values into Results. They never write to
// data/dev, and nothing here is an Excel result.
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { buildPack, readAnswers, tableColumns, type Pack } from '../src/score/excelAnswers';
import type { Contract } from '../src/shared/types';

const contract: Contract = {
  inputs: { day: { sheet: 'S', cell: 'B1', type: 'date' }, flag: { sheet: 'S', cell: 'B2', type: 'boolean' } },
  outputs: { total: { sheet: 'S', cell: 'C1', type: 'money' } },
};
const keyCells = ['S!C1', 'S!D1'];
const pack: Pack = {
  name: 'demo',
  workbook: {
    sheets: [
      {
        name: 'S',
        hidden: false,
        hiddenRows: [3],
        cells: { B1: { value: 1 }, B2: { value: false }, C1: { formula: 'B1*2' }, D1: { value: 'note' } },
      },
    ],
  },
  cases: [
    { id: 'case-1', inputs: { day: '2026-01-01', flag: true } },
    { id: 'case-2', inputs: { day: '2026-01-02', flag: false } },
  ],
};

async function filled(change: (book: ExcelJS.Workbook) => void = () => {}) {
  const book = await buildPack(pack, contract, keyCells);
  const results = book.getWorksheet('Results')!;
  results.addRow([1, 11, 'note']);
  results.addRow([2, { error: '#N/A' }, 'note']);
  change(book);
  const copy = new ExcelJS.Workbook();
  await copy.xlsx.load(await book.xlsx.writeBuffer());
  return copy;
}
const read = async (change?: (book: ExcelJS.Workbook) => void) =>
  readAnswers(await filled(change), pack, contract, keyCells);

describe('answers calculated by hand', () => {
  it('prepares a data table and an empty Results sheet', async () => {
    const book = await buildPack(pack, contract, keyCells);
    expect(tableColumns(contract, keyCells)).toEqual(['S!C1', 'S!D1']);
    expect(book.getWorksheet('S')!.getCell('B1').formula).toBe('INDEX(Cases!$B$2:$B$3,Run!$A$1)');
    expect(book.getWorksheet('Run')!.getCell('B3').formula).toBe('S!C1');
    expect(book.getWorksheet('Results')!.actualRowCount).toBe(1);
  });

  it('refuses a file whose Results sheet was never filled', async () => {
    const untouched = await buildPack(pack, contract, keyCells);
    expect(() => readAnswers(untouched, pack, contract, keyCells)).toThrow('needs 2 rows');
  });

  it('returns exactly what was pasted, including errors', async () => {
    expect(await read()).toEqual([
      { id: 'case-1', outputs: { total: 11 }, keyCells: { 'S!C1': 11, 'S!D1': 'note' } },
      { id: 'case-2', outputs: { total: { error: '#N/A' } }, keyCells: { 'S!C1': { error: '#N/A' }, 'S!D1': 'note' } },
    ]);
  });

  it.each<[string, (book: ExcelJS.Workbook) => void, string]>([
    ['a changed formula', (b) => (b.getWorksheet('S')!.getCell('C1').value = { formula: 'B1*3' }), 'S!C1 was changed'],
    ['a changed fixed value', (b) => (b.getWorksheet('S')!.getCell('D1').value = 'x'), 'S!D1 was changed'],
    ['an added cell', (b) => (b.getWorksheet('S')!.getCell('F9').value = 1), 'S!F9 was added'],
    ['a changed case', (b) => (b.getWorksheet('Cases')!.getCell('C2').value = false), 'Cases row 2'],
    ['a changed header', (b) => (b.getWorksheet('Results')!.getCell('B1').value = 'x'), 'header'],
    ['a missing row', (b) => b.getWorksheet('Results')!.spliceRows(3, 1), 'needs 2 rows'],
    ['rows out of order', (b) => (b.getWorksheet('Results')!.getCell('A2').value = 2), 'out of order'],
    ['an empty answer', (b) => (b.getWorksheet('Results')!.getCell('B2').value = null), 'empty'],
    ['pasted formulas', (b) => (b.getWorksheet('Results')!.getCell('B2').value = { formula: 'S!C1' }), 'Paste Special'],
    [
      'a table that never calculated',
      (b) => (b.getWorksheet('Results')!.getCell('B3').value = 11),
      'every row is identical',
    ],
  ])('refuses %s', async (_, change, message) => {
    await expect(read(change)).rejects.toThrow(message);
  });
});
