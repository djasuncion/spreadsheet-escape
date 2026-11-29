// Prepares workbooks for a person to calculate in desktop Excel, and reads them back.
// It never starts or controls Excel. See docs/EXCEL.md.
//   npm run excel -- pack
//   npm run excel -- check <name>
//   npm run excel -- import "<Excel version>"
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import ExcelJS from 'exceljs';
import { readWorkbook } from '../src/extract/read';
import { buildPack, readAnswers, type Pack } from '../src/score/excelAnswers';
import { applyPatches } from '../src/shared/cells';
import type { Case, CellPatch, Contract } from '../src/shared/types';

const DATA = 'data/dev';
const OUT = 'out/excel';

const load = <T>(path: string): T => JSON.parse(readFileSync(`${DATA}/${path}`, 'utf8')) as T;
const contract = load<Contract>('contract.json');
const cases = load<Case[]>('cases.json');
const decisions = load<Record<string, 'keep' | 'fix'>>('decisions.json');
type Item = { id: string; keyCells: string[]; fix?: CellPatch[] };
const planted = load<{ rules: Item[]; errors: Item[] }>('expected/planted.json');
const keyCells = [...new Set([...planted.rules, ...planted.errors].flatMap((p) => p.keyCells))];

const messy = await readWorkbook(`${DATA}/workbook.xlsx`);
// Every tenth case, so the choice does not depend on any result.
const tenth = cases.filter((_, i) => i % 10 === 0);
const packs: Pack[] = [
  { name: 'kept', workbook: messy, cases },
  {
    name: 'recommended',
    workbook: applyPatches(messy, planted.errors.filter((e) => decisions[e.id] === 'fix').flatMap((e) => e.fix ?? [])),
    cases,
  },
  ...planted.errors.map((e) => ({ name: `fix-${e.id}`, workbook: applyPatches(messy, e.fix ?? []), cases: tenth })),
];

const [command, version] = process.argv.slice(2);

if (command === 'pack') {
  mkdirSync(OUT, { recursive: true });
  for (const pack of packs) {
    const path = `${OUT}/${pack.name}.xlsx`;
    // Never overwrite work a person may have done.
    if (existsSync(path)) {
      console.log(`kept existing ${path}`);
      continue;
    }
    const book = await buildPack(pack, contract, keyCells);
    await book.xlsx.writeFile(path);
    const last = book.getWorksheet('Run')!.getColumn(book.getWorksheet('Run')!.columnCount).letter;
    console.log(`${path}  select Run!A3:${last}${pack.cases.length + 3}`);
  }
} else if (command === 'check') {
  const pack = packs.find((p) => p.name === version);
  if (!pack) throw new Error(`Give one of: ${packs.map((p) => p.name).join(', ')}`);
  const book = new ExcelJS.Workbook();
  await book.xlsx.readFile(`${OUT}/${pack.name}.xlsx`);
  console.log(`${pack.name}: ${readAnswers(book, pack, contract, keyCells).length} rows read. Nothing was written.`);
} else if (command === 'import') {
  if (!version) throw new Error('Give the Excel version: npm run excel -- import "<version>"');
  const answers = new Map<string, ReturnType<typeof readAnswers>>();
  // Every file is read and checked before anything is written.
  for (const pack of packs) {
    const book = new ExcelJS.Workbook();
    await book.xlsx.readFile(`${OUT}/${pack.name}.xlsx`);
    answers.set(pack.name, readAnswers(book, pack, contract, keyCells));
  }
  const json = (path: string, data: unknown) => writeFileSync(`${DATA}/${path}`, `${JSON.stringify(data, null, 1)}\n`);
  json('expected/answers.json', answers.get('kept'));
  json('expected/answers-fixed.json', answers.get('recommended'));
  json(
    'expected/single-fixes.json',
    Object.fromEntries(planted.errors.map((e) => [e.id, answers.get(`fix-${e.id}`)])),
  );
  const files = (readdirSync(DATA, { recursive: true, withFileTypes: true }))
    .filter((f) => f.isFile() && !['manifest.json', '.gitattributes', '.gitkeep'].includes(f.name))
    .map((f) => `${f.parentPath}/${f.name}`.replaceAll('\\', '/').slice(DATA.length + 1))
    .sort();
  json('manifest.json', {
    excelVersion: version,
    method: 'Calculated by a person in desktop Excel with a data table',
    seed: 20261129,
    date: new Date().toISOString().slice(0, 10),
    files: Object.fromEntries(files.map((f) => [f, createHash('sha256').update(readFileSync(`${DATA}/${f}`)).digest('hex')])),
  });
  console.log(`Imported ${packs.length} workbooks. Now run: npm run score`);
} else {
  console.log('Use: npm run excel -- pack | check <name> | import "<Excel version>"');
  process.exitCode = 1;
}
