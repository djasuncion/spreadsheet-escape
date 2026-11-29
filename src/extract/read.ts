import ExcelJS from 'exceljs';
import { isoToSerial } from '../shared/cells';
import type { Cell, Workbook } from '../shared/types';

function toCell(value: ExcelJS.CellValue, where: string): Cell | null {
  if (value === null || value === undefined) return null;
  if (typeof value === 'number' || typeof value === 'string' || typeof value === 'boolean') return { value };
  if (value instanceof Date) return { value: isoToSerial(value.toISOString().slice(0, 10)) };
  if (typeof value === 'object' && 'formula' in value && value.formula) return { formula: value.formula };
  throw new Error(`Unsupported cell content at ${where}`);
}

/** Step 1: plain code reads every cell and formula, including hidden rows and sheets. */
export async function readWorkbook(path: string): Promise<Workbook> {
  const book = new ExcelJS.Workbook();
  await book.xlsx.readFile(path);
  return {
    sheets: book.worksheets.map((source) => {
      const cells: Record<string, Cell> = {};
      const hiddenRows: number[] = [];
      source.eachRow({ includeEmpty: false }, (row, number) => {
        if (row.hidden) hiddenRows.push(number);
        row.eachCell({ includeEmpty: false }, (cell) => {
          const read = toCell(cell.value, `${source.name}!${cell.address}`);
          if (read) cells[cell.address] = read;
        });
      });
      return { name: source.name, hidden: source.state !== 'visible', hiddenRows, cells };
    }),
  };
}
