export type ErrorValue = { error: string };
export type CellValue = number | string | boolean | null | ErrorValue;

export type Cell = { value?: number | string | boolean; formula?: string };
export type Sheet = {
  name: string;
  hidden: boolean;
  hiddenRows: number[];
  hiddenColumns?: string[];
  /** Comments and validation rules, keyed by cell. */
  comments?: Record<string, string>;
  validations?: Record<string, string>;
  cells: Record<string, Cell>;
};
export type Workbook = { sheets: Sheet[]; names?: { name: string; ranges: string[] }[] };

export type InputType = 'text' | 'date' | 'number' | 'boolean';
export type OutputType = 'money' | 'number' | 'text';

export type InputSpec = {
  sheet: string;
  cell: string;
  type: InputType;
  min?: number | string;
  max?: number | string;
  options?: string[];
};
export type OutputSpec = { sheet: string; cell: string; type: OutputType };
export type Contract = {
  inputs: Record<string, InputSpec>;
  outputs: Record<string, OutputSpec>;
};

export type InputValue = number | string | boolean;
export type Case = { id: string; inputs: Record<string, InputValue> };

/** Replaces one cell. An empty patch (no value, no formula) clears it. */
export type CellPatch = Cell & { cell: string };
