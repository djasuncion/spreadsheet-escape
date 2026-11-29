// Builds the dev workbook, its contract, cases and answer key. All data is invented.
import { mkdirSync, writeFileSync } from 'node:fs';
import ExcelJS from 'exceljs';
import { createEngine } from '../src/engine/engine';
import { boundaryShare, generateCases, type Boundaries } from '../src/pipeline/cases';
import { applyPatches, columnLetters } from '../src/shared/cells';
import type { Case, Cell, CellPatch, Contract, Sheet, Workbook } from '../src/shared/types';

const SEED = 20261129;
const OUT = 'data/dev';

type Row = (string | number | boolean | Cell | null)[];

function sheet(name: string, rows: Record<number, Row>, hiddenRows: number[] = []): Sheet {
  const cells: Sheet['cells'] = {};
  for (const [row, values] of Object.entries(rows)) {
    values.forEach((value, i) => {
      if (value === null) return;
      cells[`${columnLetters(i + 1)}${row}`] = typeof value === 'object' ? value : { value };
    });
  }
  return { name, hidden: false, hiddenRows, cells };
}

const f = (formula: string): Cell => ({ formula });

const ORIGINS = ['Ashford', 'Brookvale', 'Corwin'];
const DESTINATIONS = ['Delmar', 'Eastgate', 'Fenwick', 'Glenrock', 'Harlow', 'Ironwood'];
const ZONES = [
  [1, 2, 3, 4, 2, 5],
  [2, 1, 3, 5, 4, 3],
  [4, 3, 1, 2, 5, 4],
];
const MISSING_LANE = 'Corwin-Ironwood';
const lanes = ORIGINS.flatMap((origin, o) =>
  DESTINATIONS.map((destination, d) => {
    const zone = (ZONES[o] as number[])[d] as number;
    return [`${origin}-${destination}`, origin, destination, zone, zone + 1] as const;
  }),
).filter((lane) => lane[0] !== MISSING_LANE);
const laneEnd = lanes.length + 1;

const lanesSheet = sheet('Lanes', {
  1: ['Lane', 'Origin', 'Destination', 'Zone', 'Transit days'],
  ...Object.fromEntries(lanes.map((lane, i) => [i + 2, [...lane]])),
});

// Rate table: each column is a formula off the one before it.
const BASE_RATE = [28.4, 33.1, 39.75, 46.2, 54.6];
const FIRST_MINIMUM = [95, 110, 125, 140, 165];
const rateRow = (zone: number): Row => {
  const r = zone + 2;
  const factor = zone === 4 ? 0.85 : 0.9;
  const columns = ['B', 'C', 'D', 'E'].map((prior): Cell | number => f(`ROUND(${prior}${r}*${factor},2)`));
  if (zone === 2) columns[2] = 25.1; // typed over the formula
  return [
    zone,
    BASE_RATE[zone - 1] as number,
    ...columns,
    zone === 4 ? ({ value: '140' } as Cell) : (FIRST_MINIMUM[zone - 1] as number),
    Math.round((BASE_RATE[zone - 1] as number) * 56) / 100,
  ];
};
const ratesSheet = sheet('Rates', {
  1: ['Rate per 100 lb by zone and weight break'],
  2: ['Zone', 0, 500, 1000, 2000, 5000, 'Minimum', 'Carrier cost per 100 lb'],
  ...Object.fromEntries([1, 2, 3, 4, 5].map((zone) => [zone + 2, rateRow(zone)])),
});

const CUSTOMERS: [string, string, string, string, string][] = [
  ['Alder Home Goods', 'B', 'Net 30', '', 'N'],
  ['Beacon Tools', 'C', 'Net 15', '', 'N'],
  ['Cobalt Garden Supply', 'A', 'Net 30', '', 'N'],
  ['Dune Office Co', 'C', 'Net 30', 'FLAT12', 'N'],
  ['Elm & Finch', 'B', 'Prepaid', '', 'Y'],
  ['Foxglove Foods', 'A', 'Net 45', 'FLAT12', 'N'],
  ['Granite Pet Care', 'C', 'Net 15', '', 'N'],
  ['Quillon Paper', 'B', 'Net 30', '', 'N'],
  ['Harbor Lane Crafts', 'C', 'Net 30', '', 'N'],
  ['Juniper Labs', 'A', 'Net 30', '', 'N'],
];
const OLD_ROW: [string, string, string, string, string] = ['Beacon Tools', 'A', 'Net 15', '', 'N'];
// The old Beacon row sits above the current one and is hidden.
const customerRows = [CUSTOMERS[0]!, OLD_ROW, ...CUSTOMERS.slice(1)];
const customersSheet = sheet(
  'Customers',
  {
    1: ['Customer', 'Tier', 'Terms', 'Deal', 'Credit hold', null, null, 'Tier', 'Discount'],
    ...Object.fromEntries(customerRows.map((row, i) => [i + 2, [...row]])),
    2: [...(customerRows[0] as string[]), null, null, 'A', 0.15],
    3: [...(customerRows[1] as string[]), null, null, 'B', 0.1],
    4: [...(customerRows[2] as string[]), null, null, 'C', 0.05],
  },
  [3],
);

const FUEL: [string, number][] = [
  ['2026-01-01', 0.182],
  ['2026-02-16', 0.191],
  ['2026-04-01', 0.205],
  ['2026-05-18', 0.214],
  ['2026-07-01', 0.228],
  ['2026-08-17', 0.221],
  ['2026-10-01', 0.236],
];
const serial = (iso: string) => Math.round((Date.parse(`${iso}T00:00:00Z`) - Date.UTC(1899, 11, 30)) / 86_400_000);
const settingsSheet = sheet('Settings', {
  1: ['Fuel surcharge'],
  2: ['From date', 'Percent'],
  ...Object.fromEntries(FUEL.map(([date, pct], i) => [i + 3, [serial(date), pct]])),
  12: ['Accessorial fees'],
  13: ['Liftgate', 65],
  14: ['Residential delivery', 85],
  15: ['Each pallet over 4', 15, 'Carrier raised pallet handling to 18 on 2026-07-01'],
  16: ['Declared value rate over 5,000', 0.006],
  18: ['Thresholds'],
  19: ['Dimensional divisor', 194],
  20: ['Cube size where dimensional weight applies', 130000],
  21: ['Manager: total from', 2500],
  22: ['Manager: margin below', 18],
  23: ['Owner: total from', 6000],
  24: ['Owner: margin below', 10],
  26: ['Notes'],
  27: ['Weight breaks start AT the break weight (500 lb is in the 500 column)'],
  28: ['Ask Rosa before changing anything on Quote col E'],
});

const quoteSheet = sheet('Quote', {
  1: ['Larkspur Freight Desk quote (demo data)'],
  3: ['Customer', 'Cobalt Garden Supply', null, 'Zone', f(`IFERROR(INDEX(Lanes!$D$2:$D$${laneEnd},MATCH(B4&"-"&B5,Lanes!$A$2:$A$${laneEnd},0)),3)`), null, 'Billable weight', f('IF(B3="Quillon Paper",B8,IF(E4>Settings!$B$20,MAX(B8,E5),B8))')],
  4: ['Origin', 'Ashford', null, 'Cube (cu in)', f('B9*B10*B11*B7'), null, 'Base charge', f('ROUND(MAX(E10,E11,IF(AND(B13,E3=5),E11+15,0)),2)')],
  5: ['Destination', 'Eastgate', null, 'Dim weight', f('ROUNDUP(E4/Settings!$B$19,0)'), null, 'Fuel surcharge', f('ROUND(H4*E13,2)')],
  6: ['Ship date', serial('2026-06-10'), null, 'Break column', f('MATCH(H3-1,Rates!$B$2:$F$2,1)'), null, 'Accessorials', f('ROUND(SUM(E14:E17)+E14,2)')],
  7: ['Pallets', 3, null, 'Rate', f('INDEX(Rates!$B$3:$F$7,E3,E6)'), null, 'Discount', f('ROUND(H4*E19,2)')],
  8: ['Weight (lb)', 1450, null, 'Linehaul', f('H3/100*E7'), null, 'Total', f('ROUND(H4+H5+H6-H7,2)')],
  9: ['Length (in)', 48, null, 'Next break charge', f('IF(E6<5,INDEX(Rates!$B$2:$F$2,1,E6+1)/100*INDEX(Rates!$B$3:$F$7,E3,E6+1),E8)'), null, 'Margin %', f('(H8-E21)/H8*100')],
  10: ['Width (in)', 40, null, 'Better of the two', f('MIN(E8,E9)'), null, 'Approval', f('IF(OR(E20="Y",H8>=Settings!$B$23,H9<Settings!$B$24),"Owner",IF(OR(H8>=Settings!$B$21,H9<Settings!$B$22),"Manager","None"))')],
  11: ['Height (in)', 52, null, 'Zone minimum', f('INDEX(Rates!$G$3:$G$7,E3)')],
  12: ['Liftgate', false, null, 'Fuel table rate', f('VLOOKUP(B6,Settings!$A$3:$B$8,2,TRUE)')],
  13: ['Residential', false, null, 'Fuel applied', f('IF(E3=1,E12/2,E12)')],
  14: ['Declared value', 3200, null, 'Liftgate fee', f('IF(AND(B12,H3<5000),Settings!$B$13,0)')],
  15: [null, null, null, 'Residential fee', f('IF(B13,Settings!$B$13,0)')],
  16: [null, null, null, 'Pallet handling', f('MAX(0,B7-4)*Settings!$B$15')],
  17: [null, null, null, 'Value cover', f('IF(B14>5000,(B14-5000)*Settings!$B$16,0)')],
  18: [null, null, null, 'Tier', f('VLOOKUP(B3,Customers!$A$2:$B$12,2,FALSE)')],
  19: [null, null, null, 'Discount rate', f('IF(WEEKDAY(B6,2)>5,0,IF(VLOOKUP(B3,Customers!$A$2:$D$12,4,FALSE)="FLAT12",MAX(0.12,VLOOKUP(E18,Customers!$H$2:$I$4,2,FALSE)),VLOOKUP(E18,Customers!$H$2:$I$4,2,FALSE)))')],
  20: [null, null, null, 'Credit hold', f('VLOOKUP(B3,Customers!$A$2:$E$12,5,FALSE)')],
  21: [null, null, null, 'Carrier cost', f('H3/100*INDEX(Rates!$H$3:$H$7,E3)*(1+E13)+E16+E17*0.5')],
});

const messy: Workbook = { sheets: [quoteSheet, lanesSheet, ratesSheet, customersSheet, settingsSheet] };

const input = (cell: string, type: Contract['inputs'][string]['type'], extra: object = {}) => ({ sheet: 'Quote', cell, type, ...extra });
const output = (cell: string, type: Contract['outputs'][string]['type']) => ({ sheet: 'Quote', cell, type });

const contract: Contract = {
  inputs: {
    customer: input('B3', 'text', { options: CUSTOMERS.map((c) => c[0]) }),
    origin: input('B4', 'text', { options: ORIGINS }),
    destination: input('B5', 'text', { options: DESTINATIONS }),
    shipDate: input('B6', 'date', { min: '2026-01-02', max: '2026-12-30' }),
    pallets: input('B7', 'number', { min: 1, max: 12 }),
    weight: input('B8', 'number', { min: 150, max: 9000 }),
    length: input('B9', 'number', { min: 24, max: 60 }),
    width: input('B10', 'number', { min: 24, max: 48 }),
    height: input('B11', 'number', { min: 20, max: 72 }),
    liftgate: input('B12', 'boolean'),
    residential: input('B13', 'boolean'),
    declaredValue: input('B14', 'number', { min: 0, max: 40000 }),
  },
  outputs: {
    billableWeight: output('H3', 'number'),
    baseCharge: output('H4', 'money'),
    fuelSurcharge: output('H5', 'money'),
    accessorials: output('H6', 'money'),
    discount: output('H7', 'money'),
    total: output('H8', 'money'),
    marginPercent: output('H9', 'number'),
    approval: output('H10', 'text'),
  },
};

const around = (values: number[]) => values.flatMap((v) => [v - 1, v, v + 1]);
const aroundDates = FUEL.slice(1).flatMap(([date]) =>
  [-1, 0, 1].map((d) => new Date(Date.parse(`${date}T00:00:00Z`) + d * 86_400_000).toISOString().slice(0, 10)),
);
const boundaries: Boundaries = {
  weight: [150, 180, 220, ...around([500, 1000, 2000, 5000])],
  shipDate: [...aroundDates, '2026-06-13', '2026-06-14', '2026-06-15'],
  pallets: [3, 4, 5],
  declaredValue: around([5000]),
};

type Planted = {
  id: string;
  type?: string;
  keyCells: string[];
  description: string;
  affectsOutput?: boolean;
  fix?: CellPatch[];
};

const q = (cell: string, formula: string): CellPatch => ({ cell: `Quote!${cell}`, formula });

const rules: Planted[] = [
  { id: 'R1', keyCells: ['Quote!H3'], description: 'Quillon Paper is billed on actual weight, never dimensional weight.' },
  { id: 'R2', keyCells: ['Quote!H3', 'Settings!B20'], description: 'Dimensional weight applies only when the cube is above 130,000 cubic inches.' },
  { id: 'R3', keyCells: ['Quote!E10', 'Quote!E9'], description: 'The shipment is charged as the next weight break when that is cheaper.' },
  { id: 'R4', keyCells: ['Quote!H4'], description: 'Residential deliveries into zone 5 have a minimum charge 15 higher.' },
  { id: 'R5', keyCells: ['Quote!E13'], description: 'Zone 1 pays half the fuel surcharge.' },
  { id: 'R6', keyCells: ['Quote!E14'], description: 'Liftgate is free at 5,000 lb billable or more.' },
  { id: 'R7', keyCells: ['Quote!E16'], description: 'Pallet handling is charged for each pallet over four.' },
  { id: 'R8', keyCells: ['Quote!E17'], description: 'Declared value above 5,000 costs 0.6 percent of the excess.' },
  { id: 'R9', keyCells: ['Quote!E19'], description: 'Weekend ship dates get no discount.' },
  { id: 'R10', keyCells: ['Quote!E19'], description: 'The FLAT12 deal gives 12 percent unless the tier discount is higher.' },
];

const errors: Planted[] = [
  { id: 'E1', type: 'range-too-short', keyCells: ['Quote!E12'], description: 'The fuel lookup stops before the last date row, so the newest rate is never used.', fix: [q('E12', 'VLOOKUP(B6,Settings!$A$3:$B$9,2,TRUE)')] },
  { id: 'E2', type: 'hardcoded-over-formula', keyCells: ['Rates!E4'], description: 'One zone 2 rate was typed over its formula.', fix: [{ cell: 'Rates!E4', formula: 'ROUND(D4*0.9,2)' }] },
  { id: 'E3', type: 'wrong-reference', keyCells: ['Quote!E15'], description: 'The residential fee points at the liftgate fee.', fix: [q('E15', 'IF(B13,Settings!$B$14,0)')] },
  { id: 'E4', type: 'number-as-text', keyCells: ['Rates!G6'], description: 'The zone 4 minimum is stored as text, so MAX ignores it.', fix: [{ cell: 'Rates!G6', value: 140 }] },
  { id: 'E5', type: 'duplicate-key', keyCells: ['Customers!A3', 'Customers!B3', 'Customers!A4'], description: 'A hidden old Beacon Tools row is found first and gives the old tier.', fix: ['A3', 'B3', 'C3', 'D3', 'E3'].map((c) => ({ cell: `Customers!${c}` })) },
  { id: 'E6', type: 'wrong-boundary', keyCells: ['Quote!E6'], description: 'A shipment exactly on a weight break gets the lower break.', fix: [q('E6', 'MATCH(H3,Rates!$B$2:$F$2,1)')] },
  { id: 'E7', type: 'stale-value', keyCells: ['Settings!B15', 'Settings!C15'], description: 'Pallet handling still holds the fee from before July 2026.', fix: [{ cell: 'Settings!B15', value: 18 }] },
  { id: 'E8', type: 'double-count', keyCells: ['Quote!H6'], description: 'The liftgate fee is added twice.', fix: [q('H6', 'ROUND(SUM(E14:E17),2)')] },
  { id: 'E9', type: 'swallowed-error', keyCells: ['Quote!E3'], description: 'An unknown lane is silently priced as zone 3.', fix: [q('E3', `INDEX(Lanes!$D$2:$D$${laneEnd},MATCH(B4&"-"&B5,Lanes!$A$2:$A$${laneEnd},0))`)] },
  { id: 'E10', type: 'inconsistent-formula', keyCells: ['Rates!C6', 'Rates!D6', 'Rates!E6', 'Rates!F6'], description: 'The zone 4 row steps down by 0.85 while every other row uses 0.9.', fix: [['C6', 'B6'], ['D6', 'C6'], ['E6', 'D6'], ['F6', 'E6']].map(([cell, prior]) => ({ cell: `Rates!${cell}`, formula: `ROUND(${prior}*0.9,2)` })) },
];

const KEEP = ['E2', 'E4', 'E7', 'E10'];
const decisions = Object.fromEntries(errors.map((e) => [e.id, KEEP.includes(e.id) ? 'keep' : 'fix']));

const cases = generateCases(contract, boundaries, 1000, SEED);

/**
 * The cube limit and the approval thresholds depend on several inputs together, so cases on each side
 * of them are searched for: the closest value below and above, and a hit exactly on the limit.
 */
function thresholdCases(): Case['inputs'][] {
  const engine = createEngine(messy, contract);
  const sample = generateCases(contract, boundaries, 6000, SEED + 1).map((c) => c.inputs);
  // Large shipments too, because the highest totals are rare in an even sample.
  const heavy = sample.map((inputs, i): Case['inputs'] => ({
    ...inputs,
    pallets: 10 + (i % 3),
    weight: 8000 + ((i * 37) % 1001),
    length: 56 + (i % 5),
    width: 44 + (i % 5),
    height: 66 + (i % 7),
    declaredValue: 30000 + ((i * 101) % 10001),
    // Weekend ship dates carry no discount, and the zone 5 lane with residential delivery costs most.
    ...(i % 2 === 0 ? { shipDate: i % 4 === 0 ? '2026-07-04' : '2026-10-03' } : {}),
    ...(i % 3 === 0 ? { origin: 'Ashford', destination: 'Ironwood', residential: true } : {}),
  }));
  // Variations around the largest shipment on the costliest lane, on a Saturday with a high fuel rate.
  const largest = CUSTOMERS.flatMap(([customer]) =>
    [69, 70, 71, 72].flatMap((height) =>
      [58, 59, 60].map((length): Case['inputs'] => ({
        customer, origin: 'Ashford', destination: 'Ironwood', shipDate: '2026-07-04', pallets: 12,
        weight: 9000, length, width: 48, height, liftgate: false, residential: true, declaredValue: 40000,
      })),
    ),
  );
  const candidates = [...sample, ...heavy, ...largest];
  const read = (inputs: Case['inputs'], cell: string) => {
    engine.setInputs(inputs);
    return engine.read(cell);
  };
  const found: Case['inputs'][] = [];

  const limits: [string, number][] = [
    ['Quote!E4', 130_000],
    ['Quote!H8', 2500],
    ['Quote!H8', 6000],
    ['Quote!H9', 18],
    ['Quote!H9', 10],
  ];
  type Best = { distance: number; inputs: Case['inputs'] } | undefined;
  const best = limits.map((): [Best, Best] => [undefined, undefined]);
  for (const inputs of candidates) {
    engine.setInputs(inputs);
    limits.forEach(([cell, limit], i) => {
      const value = engine.read(cell);
      if (typeof value !== 'number' || value === limit) return;
      const side = value < limit ? 0 : 1;
      const distance = Math.abs(value - limit);
      const current = best[i]![side];
      if (!current || distance < current.distance) best[i]![side] = { distance, inputs };
    });
  }
  limits.forEach(([cell, limit], i) => {
    const [below, above] = best[i]!;
    console.log(`threshold ${cell} ${limit}: nearest below ${below?.distance.toFixed(4) ?? 'none'}, above ${above?.distance.toFixed(4) ?? 'none'}`);
    for (const side of [below, above]) if (side) found.push(side.inputs);
  });

  // Exactly 130,000 cubic inches, light enough that dimensional weight would change the price.
  const cube = { pallets: 5, length: 40, width: 25, height: 26, weight: 300, customer: 'Cobalt Garden Supply' };
  found.push({ ...candidates[0]!, ...cube });

  // Declared value above 5,000 moves the total by 0.6 cents per unit, so an exact total can be solved for.
  for (const [limit, marginFloor] of [[2500, 18], [6000, 10]] as const) {
    let hit: Case['inputs'] | undefined;
    for (const inputs of candidates) {
      if (inputs.customer === 'Elm & Finch') continue;
      const start = { ...inputs, declaredValue: 5000 };
      const total = read(start, 'Quote!H8');
      if (typeof total !== 'number' || total >= limit || limit - total > 200) continue;
      const guess = 5000 + Math.round((limit - total) / 0.006);
      for (let declaredValue = guess - 3; declaredValue <= guess + 3 && !hit; declaredValue += 1) {
        const trial = { ...inputs, declaredValue };
        // The other approval reasons must not apply, so the total alone decides.
        if (declaredValue <= 40000 && read(trial, 'Quote!H8') === limit && Number(read(trial, 'Quote!H9')) >= marginFloor) {
          hit = trial;
        }
      }
      if (hit) break;
    }
    console.log(`threshold Quote!H8 ${limit}: exact ${hit ? 'found' : 'NOT found'}`);
    // Two units of declared value either way is about one cent just below and just above.
    if (hit) {
      const value = Number(hit.declaredValue);
      found.push(hit, { ...hit, declaredValue: value - 2 }, { ...hit, declaredValue: Math.min(40000, value + 2) });
    }
  }
  engine.dispose();
  return found;
}

thresholdCases().forEach((inputs, i, all) => {
  const at = cases.length - all.length + i;
  cases[at] = { id: cases[at]!.id, inputs };
});

function run(workbook: Workbook): string[] {
  const engine = createEngine(workbook, contract);
  const results = cases.map((c) => {
    engine.setInputs(c.inputs);
    return JSON.stringify(engine.outputs());
  });
  engine.dispose();
  return results;
}

const kept = run(messy);
console.log(`cases with a workbook error (engine): ${kept.filter((r) => r.includes('"error"')).length}`);
for (const error of errors) {
  const single = run(applyPatches(messy, error.fix ?? []));
  error.affectsOutput = single.some((result, i) => result !== kept[i]);
  console.log(`${error.id} changes ${single.filter((r, i) => r !== kept[i]).length} cases (engine)`);
}

async function writeXlsx(workbook: Workbook, path: string) {
  const book = new ExcelJS.Workbook();
  book.creator = 'Demo data';
  book.lastModifiedBy = 'Demo data';
  book.created = book.modified = new Date('2026-11-29T00:00:00Z');
  for (const source of workbook.sheets) {
    const target = book.addWorksheet(source.name);
    target.columns = Array.from({ length: 9 }, (_, i) => ({ width: i === 0 || i === 3 ? 30 : 16 }));
    for (const [address, cell] of Object.entries(source.cells)) {
      target.getCell(address).value = cell.formula === undefined ? cell.value! : { formula: cell.formula };
    }
    for (const row of source.hiddenRows) target.getRow(row).hidden = true;
  }
  const quote = book.getWorksheet('Quote')!;
  quote.getCell('B6').numFmt = 'yyyy-mm-dd';
  const settings = book.getWorksheet('Settings')!;
  FUEL.forEach((_, i) => (settings.getCell(`A${i + 3}`).numFmt = 'yyyy-mm-dd'));
  await book.xlsx.writeFile(path);
}

const json = (path: string, data: unknown) => writeFileSync(`${OUT}/${path}`, `${JSON.stringify(data, null, 1)}\n`);

mkdirSync(`${OUT}/expected`, { recursive: true });
await writeXlsx(messy, `${OUT}/workbook.xlsx`);
const recommended = errors.filter((e) => decisions[e.id] === 'fix').flatMap((e) => e.fix ?? []);
await writeXlsx(applyPatches(messy, recommended), `${OUT}/workbook-fixed.xlsx`);
json('contract.json', contract);
json('cases.json', cases);
json('decisions.json', decisions);
json('expected/planted.json', { rules, errors });
console.log(`cases ${cases.length}, on a boundary ${(boundaryShare(cases, boundaries) * 100).toFixed(1)}%`);
console.log(`errors that change an output (engine): ${errors.filter((e) => e.affectsOutput).length} of ${errors.length}`);
