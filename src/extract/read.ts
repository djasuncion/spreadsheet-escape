import ExcelJS from 'exceljs';
import { columnLetters, columnNumber, isoToSerial, parseAddress } from '../shared/cells';
import type { Cell, Sheet, Workbook } from '../shared/types';

/** Moves relative references. Text in double quotes and quoted sheet names are left exactly as written. */
export function shiftFormula(formula: string, rows: number, columns: number): string {
  return formula
    .split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/)
    .map((part, i) =>
      i % 2 === 1
        ? part
        : part.replace(
            /(?<![A-Za-z0-9_.$])(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)(?![A-Za-z0-9_(!])/g,
            (_, fixedColumn: string, column: string, fixedRow: string, row: string) =>
              `${fixedColumn}${fixedColumn ? column : columnLetters(columnNumber(column) + columns)}` +
              `${fixedRow}${fixedRow ? row : Number(row) + rows}`,
          ),
    )
    .join('');
}

export function readCell(cell: ExcelJS.Cell, where: string): Cell | null {
  const value = cell.value;
  if (value === null || value === undefined) return null;
  if (typeof value === 'number' || typeof value === 'string' || typeof value === 'boolean') return { value };
  if (value instanceof Date) return { value: isoToSerial(value.toISOString().slice(0, 10)) };
  if (typeof value === 'object' && 'formula' in value && value.formula) return { formula: value.formula };
  // Excel stores filled-down cells as "the formula of that other cell, shifted".
  if (typeof value === 'object' && 'sharedFormula' in value && value.sharedFormula) {
    const master = cell.worksheet.getCell(value.sharedFormula);
    const from = parseAddress(`S!${master.address}`);
    const to = parseAddress(`S!${cell.address}`);
    const source = (master.value as { formula?: string } | null)?.formula;
    if (from && to && source) return { formula: shiftFormula(source, to.row - from.row, to.col - from.col) };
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
        const read = readCell(cell, `${source.name}!${cell.address}`);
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
