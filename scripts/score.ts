import { mergeMeasures, passes } from '../src/score/report';

const final = process.argv.includes('--final');
const measures = mergeMeasures([]);
for (const m of measures) console.log(`${m.set.padEnd(8)} ${m.status.padEnd(8)} ${m.name} ${m.detail}`.trimEnd());
process.exitCode = passes(measures, final) ? 0 : 1;
