import { writeFileSync } from 'node:fs';
import { analyze } from '../src/extract/analyze';
import { readWorkbook } from '../src/extract/read';

const workbook = await readWorkbook('data/dev/workbook.xlsx');
const analysis = analyze(workbook);
writeFileSync('data/dev/extract.json', `${JSON.stringify({ workbook, ...analysis }, null, 1)}\n`);
const cells = workbook.sheets.flatMap((s) => Object.values(s.cells));
console.log(
  `${workbook.sheets.length} sheets, ${cells.length} cells, ${cells.filter((c) => c.formula).length} formulas, ${analysis.findings.length} findings`,
);
