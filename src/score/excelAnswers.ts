// Reads answers that a person calculated in desktop Excel. Nothing here starts or controls Excel,
// and nothing here calculates a value: every answer comes from what was pasted into the Results sheet.
import ExcelJS from 'exceljs';
import { readCell } from '../extract/read';
import { columnLetters, isoToSerial } from '../shared/cells';
import type { Case, CellValue, Contract, Workbook } from '../shared/types';

export type Pack = { name: string; workbook: Workbook; cases: Case[] };
export type Answer = { id: string; outputs: Record<string, CellValue>; keyCells: Record<string, CellValue> };

/** The columns of the data table: every output, then every extra cell to record. */
export function tableColumns(contract: Contract, keyCells: string[]): string[] {
  const outputs = Object.values(contract.outputs).map((o) => `${o.sheet}!${o.cell}`);
  return [...outputs, ...keyCells.filter((c) => !outputs.includes(c))];
}

function inputValue(contract: Contract, c: Case, id: string): number | string | boolean {
  const raw = c.inputs[id];
  if (raw === undefined) throw new Error(`Case ${c.id} has no ${id}`);
  return contract.inputs[id]?.type === 'date' ? isoToSerial(String(raw)) : raw;
}

/** The workbook's own sheets, with each input cell reading the case chosen in Run!A1. */
function driven(pack: Pack, contract: Contract): Workbook {
  const sheets = pack.workbook.sheets.map((s) => ({ ...s, cells: { ...s.cells } }));
  Object.entries(contract.inputs).forEach(([, spec], i) => {
    const column = columnLetters(i + 2);
    const sheet = sheets.find((s) => s.name === spec.sheet);
    if (!sheet) throw new Error(`No sheet ${spec.sheet}`);
    sheet.cells[spec.cell] = { formula: `INDEX(Cases!$${column}$2:$${column}$${pack.cases.length + 1},Run!$A$1)` };
  });
  return { sheets };
}

export async function buildPack(pack: Pack, contract: Contract, keyCells: string[]): Promise<ExcelJS.Workbook> {
  const book = new ExcelJS.Workbook();
  book.creator = book.lastModifiedBy = 'Demo data';
  for (const source of driven(pack, contract).sheets) {
    const target = book.addWorksheet(source.name);
    for (const [address, cell] of Object.entries(source.cells)) {
      target.getCell(address).value = cell.formula === undefined ? cell.value! : { formula: cell.formula };
    }
    for (const row of source.hiddenRows) target.getRow(row).hidden = true;
  }

  const ids = Object.keys(contract.inputs);
  const cases = book.addWorksheet('Cases');
  cases.addRow(['case', ...ids]);
  for (const c of pack.cases) cases.addRow([c.id, ...ids.map((id) => inputValue(contract, c, id))]);

  const columns = tableColumns(contract, keyCells);
  const run = book.addWorksheet('Run');
  run.getCell('A1').value = 1;
  run.getCell('B1').value = 'Case number. The data table changes this cell.';
  columns.forEach((ref, i) => {
    run.getCell(2, i + 2).value = ref;
    run.getCell(3, i + 2).value = { formula: ref };
  });
  pack.cases.forEach((_, i) => (run.getCell(i + 4, 1).value = i + 1));

  book.addWorksheet('Results').addRow(['case number', ...columns]);
  for (const sheet of book.worksheets) sheet.columns.forEach((column) => (column.width = 18));
  return book;
}

function cellResult(value: ExcelJS.CellValue, where: string): CellValue {
  if (typeof value === 'number' || typeof value === 'string' || typeof value === 'boolean') return value;
  if (value && typeof value === 'object' && 'error' in value) return { error: String(value.error) };
  if (value && typeof value === 'object' && 'formula' in value) {
    throw new Error(`${where} holds a formula. Use Paste Special, Values.`);
  }
  throw new Error(`${where} is empty or unreadable`);
}

/** Checks that the saved file is the one that was prepared, then returns the pasted answers. */
export function readAnswers(book: ExcelJS.Workbook, pack: Pack, contract: Contract, keyCells: string[]): Answer[] {
  const fail = (message: string): never => {
    throw new Error(`${pack.name}: ${message}`);
  };
  const sheet = (name: string) => book.getWorksheet(name) ?? fail(`sheet ${name} is missing`);

  for (const expected of driven(pack, contract).sheets) {
    const actual = sheet(expected.name);
    for (const [address, cell] of Object.entries(expected.cells)) {
      const found = actual.getCell(address);
      const same =
        cell.formula === undefined
          ? found.value === cell.value || (cell.value === '' && found.value === null)
          : readCell(found, `${expected.name}!${address}`)?.formula?.replaceAll(' ', '') === cell.formula.replaceAll(' ', '');
      if (!same) fail(`${expected.name}!${address} was changed`);
    }
    actual.eachRow((row) =>
      row.eachCell((found) => {
        if (found.value !== null && found.value !== '' && !(found.address in expected.cells)) {
          fail(`${expected.name}!${found.address} was added`);
        }
      }),
    );
  }

  const ids = Object.keys(contract.inputs);
  const cases = sheet('Cases');
  pack.cases.forEach((c, row) => {
    [c.id, ...ids.map((id) => inputValue(contract, c, id))].forEach((value, col) => {
      if (cases.getCell(row + 2, col + 1).value !== value) fail(`Cases row ${row + 2} was changed`);
    });
  });

  const columns = tableColumns(contract, keyCells);
  const results = sheet('Results');
  columns.forEach((ref, i) => {
    if (results.getCell(1, i + 2).value !== ref) fail('the Results header was changed');
  });
  if (results.actualRowCount !== pack.cases.length + 1) {
    fail(`Results needs ${pack.cases.length} rows, found ${results.actualRowCount - 1}`);
  }

  const outputRefs = Object.fromEntries(
    Object.entries(contract.outputs).map(([id, o]) => [id, `${o.sheet}!${o.cell}`]),
  );
  const answers = pack.cases.map((c, row) => {
    if (results.getCell(row + 2, 1).value !== row + 1) fail(`Results row ${row + 2} is out of order`);
    const values = Object.fromEntries(
      columns.map((ref, i) => [
        ref,
        cellResult(results.getCell(row + 2, i + 2).value, `${pack.name} Results row ${row + 2}, ${ref}`),
      ]),
    );
    return {
      id: c.id,
      outputs: Object.fromEntries(Object.entries(outputRefs).map(([id, ref]) => [id, values[ref]!])),
      keyCells: Object.fromEntries(keyCells.map((ref) => [ref, values[ref]!])),
    };
  });
  // A table that was pasted before Excel calculated it repeats one row.
  if (answers.length > 1 && new Set(answers.map((a) => JSON.stringify(a.outputs))).size === 1) {
    fail('every row is identical. Press F9 and paste the table again.');
  }
  return answers;
}
