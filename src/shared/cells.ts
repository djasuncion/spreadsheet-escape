import type { CellPatch, Workbook } from './types';

export type Address = { sheet: string; col: number; row: number };

export function columnNumber(letters: string): number {
  return [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
}

export function columnLetters(col: number): string {
  let out = '';
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) {
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
  }
  return out;
}

/** Parses "Sheet!A1" or "Sheet!$A$1". Columns and rows start at 1. */
export function parseAddress(ref: string): Address | null {
  const match = /^([A-Za-z][A-Za-z0-9 _]*)!\$?([A-Z]{1,3})\$?([1-9]\d*)$/.exec(ref);
  if (!match) return null;
  const [, sheet = '', letters = '', row = ''] = match;
  return { sheet, col: columnNumber(letters), row: Number(row) };
}

/** Expands "Sheet!A1" or "Sheet!A1:C3" into single cell references. */
export function expandRef(ref: string): string[] | null {
  const [first = '', last] = ref.split(':');
  const start = parseAddress(first);
  if (!start) return null;
  if (last === undefined) return [`${start.sheet}!${columnLetters(start.col)}${start.row}`];
  const end = parseAddress(`${start.sheet}!${last}`);
  if (!end || end.col < start.col || end.row < start.row) return null;
  if ((end.row - start.row + 1) * (end.col - start.col + 1) > 10_000) return null;
  const out: string[] = [];
  for (let row = start.row; row <= end.row; row += 1) {
    for (let col = start.col; col <= end.col; col += 1) {
      out.push(`${start.sheet}!${columnLetters(col)}${row}`);
    }
  }
  return out;
}

export function applyPatches(workbook: Workbook, patches: CellPatch[]): Workbook {
  const sheets = workbook.sheets.map((s) => ({ ...s, cells: { ...s.cells } }));
  for (const { cell, value, formula } of patches) {
    const [name = '', address = ''] = cell.replaceAll('$', '').split('!');
    const sheet = sheets.find((s) => s.name === name);
    if (!sheet || !parseAddress(cell)) throw new Error(`Unknown patch cell ${cell}`);
    if (formula !== undefined) sheet.cells[address] = { formula };
    else if (value !== undefined) sheet.cells[address] = { value };
    else delete sheet.cells[address];
  }
  return { ...workbook, sheets };
}

const DAY = 86_400_000;
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);

export function isoToSerial(iso: string): number {
  return Math.round((Date.parse(`${iso}T00:00:00Z`) - EXCEL_EPOCH) / DAY);
}

export function serialToIso(serial: number): string {
  return new Date(EXCEL_EPOCH + serial * DAY).toISOString().slice(0, 10);
}
