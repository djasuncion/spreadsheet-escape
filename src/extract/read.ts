import ExcelJS from 'exceljs';
import { isoToSerial } from '../shared/cells';
import type { Cell, Sheet, Workbook } from '../shared/types';

function toCell(cell: ExcelJS.Cell, where: string): Cell | null {
  const value = cell.value;
  if (value === null || value === undefined) return null;
  if (typeof value === 'number' || typeof value === 'string' || typeof value === 'boolean') return { value };
  if (value instanceof Date) return { value: isoToSerial(value.toISOString().slice(0, 10)) };
  // cell.formula also translates a shared formula, which Excel writes for filled-down cells.
  if (typeof value === 'object' && ('formula' in value || 'sharedFormula' in value) && cell.formula) {
    return { formula: cell.formula };
  }
  throw new Error(`Unsupported cell content at ${where}`);
}

function noteText(note: ExcelJS.Cell['note']): string {
  if (typeof note === 'string') return note;
  return note?.texts?.map((t) => t.text).join('') ?? '';
}

/** Step 1: plain code reads every cell and formula, including hidden rows, columns and sheets. */
export function fromExcelJs(book: ExcelJS.Workbook): Workbook {
  const sheets = book.worksheets.map((source): Sheet => {
    const cells: Sheet['cells'] = {};
    const comments: Record<string, string> = {};
    const validations: Record<string, string> = {};
    const hiddenRows: number[] = [];
    source.eachRow({ includeEmpty: false }, (row, number) => {
      if (row.hidden) hiddenRows.push(number);
      row.eachCell({ includeEmpty: false }, (cell) => {
        const read = toCell(cell, `${source.name}!${cell.address}`);
        if (read) cells[cell.address] = read;
      });
    });
    source.eachRow({ includeEmpty: true }, (row) => {
      row.eachCell({ includeEmpty: true }, (cell) => {
        if (cell.note) comments[cell.address] = noteText(cell.note);
        if (cell.dataValidation) validations[cell.address] = JSON.stringify(cell.dataValidation);
      });
    });
    const hiddenColumns = (source.columns ?? []).flatMap((c) => (c.hidden && c.letter ? [c.letter] : []));
    return {
      name: source.name,
      hidden: source.state !== 'visible',
      hiddenRows,
      hiddenColumns,
      comments,
      validations,
      cells,
    };
  });
  return { sheets, names: book.definedNames.model.map(({ name, ranges }) => ({ name, ranges })) };
}

export async function readWorkbook(path: string): Promise<Workbook> {
  const book = new ExcelJS.Workbook();
  await book.xlsx.readFile(path);
  return fromExcelJs(book);
}
