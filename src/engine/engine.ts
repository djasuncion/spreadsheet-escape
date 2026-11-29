import { DetailedCellError, HyperFormula } from 'hyperformula';
import { isoToSerial, parseAddress } from '../shared/cells';
import type { Case, CellValue, Contract, Workbook } from '../shared/types';
import { installExcelRounding } from './rounding';

export type SheetEngine = {
  setInputs: (inputs: Case['inputs']) => void;
  read: (ref: string) => CellValue;
  outputs: () => Record<string, CellValue>;
  dispose: () => void;
};

/** The left side: runs the workbook's own formulas. */
export function createEngine(workbook: Workbook, contract: Contract): SheetEngine {
  const sheets = Object.fromEntries(
    workbook.sheets.map((sheet) => {
      const rows: (string | number | boolean | null)[][] = [];
      for (const [address, cell] of Object.entries(sheet.cells)) {
        const at = parseAddress(`${sheet.name}!${address}`);
        if (!at) throw new Error(`Bad cell ${sheet.name}!${address}`);
        while (rows.length < at.row) rows.push([]);
        const row = rows[at.row - 1] as (string | number | boolean | null)[];
        while (row.length < at.col) row.push(null);
        // A leading apostrophe keeps text such as "135" from being read as a number.
        const value = typeof cell.value === 'string' ? `'${cell.value}` : (cell.value ?? null);
        row[at.col - 1] = cell.formula === undefined ? value : `=${cell.formula}`;
      }
      return [sheet.name, rows];
    }),
  );
  installExcelRounding();
  const hf = HyperFormula.buildFromSheets(
    sheets,
    { licenseKey: 'gpl-v3', nullDate: { year: 1899, month: 12, day: 30 }, leapYear1900: false },
    // Excel treats bare TRUE and FALSE as values. HyperFormula needs them defined.
    [
      { name: 'TRUE', expression: '=TRUE()' },
      { name: 'FALSE', expression: '=FALSE()' },
    ],
  );

  const locate = (ref: string) => {
    const at = parseAddress(ref);
    const sheet = at ? hf.getSheetId(at.sheet) : undefined;
    if (!at || sheet === undefined) throw new Error(`Unknown cell ${ref}`);
    return { sheet, col: at.col - 1, row: at.row - 1 };
  };

  const read = (ref: string): CellValue => {
    const value = hf.getCellValue(locate(ref));
    return value instanceof DetailedCellError ? { error: value.value } : (value ?? null);
  };

  return {
    read,
    setInputs(inputs) {
      hf.batch(() => {
        for (const [id, spec] of Object.entries(contract.inputs)) {
          const raw = inputs[id];
          if (raw === undefined) throw new Error(`Missing input ${id}`);
          const value =
            spec.type === 'date' ? isoToSerial(String(raw)) : spec.type === 'text' ? `'${raw}` : raw;
          hf.setCellContents(locate(`${spec.sheet}!${spec.cell}`), [[value]]);
        }
      });
    },
    outputs: () =>
      Object.fromEntries(
        Object.entries(contract.outputs).map(([id, spec]) => [id, read(`${spec.sheet}!${spec.cell}`)]),
      ),
    dispose: () => hf.destroy(),
  };
}
