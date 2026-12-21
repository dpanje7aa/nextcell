/**
 * Child-process runner for the scalability tests (run with a capped V8 heap, e.g.
 *   tsx --max-old-space-size=1024 test/helpers/big-run.ts running 20000 /tmp/x.xlsx
 *   tsx --max-old-space-size=1024 test/helpers/big-run.ts wholecol 50000 /tmp/y.xlsx [lookups]).
 * Generates a SYNTHETIC workbook, loads it, runs the parity report, edits one cell,
 * queries the graph, and prints one JSON line with results, timings and memory.
 */
import { writeFileSync } from 'node:fs';
import { getHeapStatistics } from 'node:v8';
import { createCalcCore } from '../../src/index.js';
import { runningTotalWorkbook, wholeColumnWorkbook } from './big-synthetic.js';
import { buildXlsx } from './xlsx-builder.js';

const [kind, nArg, path, lookupsArg] = process.argv.slice(2) as [string, string, string, string | undefined];
const n = Number(nArg);
const wbSpec = kind === 'running' ? runningTotalWorkbook(n) : wholeColumnWorkbook(n, lookupsArg ? Number(lookupsArg) : undefined);
writeFileSync(path, buildXlsx(wbSpec));

let peakHeap = 0;
const sample = () => { peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed); };
const timer = setInterval(sample, 20);
const t: Record<string, number> = {};
const lap = async <T>(name: string, fn: () => T | Promise<T>): Promise<T> => {
  sample();
  const t0 = performance.now();
  const r = await fn();
  t[name] = Math.round(performance.now() - t0);
  sample();
  return r;
};

const core = createCalcCore();
const wb = await lap('load', () => core.loadWorkbook(path));
const rep = await lap('parity', () => wb.parityReport());
const out: Record<string, unknown> = {
  totalFormulaCells: rep.totalFormulaCells,
  counts: rep.counts,
  issues: rep.issues.slice(0, 5),
  rootCauses: rep.rootCauses?.length,
};
if (kind === 'running') {
  const edit = await lap('setCell', () => wb.setCell('Ledger', 'A1', '1000'));
  out.changedCount = edit.changed.length;
  out.after = {
    C: wb.getCell('Ledger', `C${n}`).value,
    D: wb.getCell('Ledger', `D${n}`).value,
    S1: wb.getCell('Summary', 'A1').value,
    S3: wb.getCell('Summary', 'A3').value,
  };
  out.dep1 = (await lap('dependents1', () => wb.dependents('Ledger', 'A1', 1))).length;
  out.depAll = (await lap('dependentsAll', () => wb.dependents('Ledger', 'B1'))).length;
  out.prec1 = (await lap('precedents1', () => wb.precedents('Summary', 'A1', 1))).length;
  out.precAll = (await lap('precedentsAll', () => wb.precedents('Summary', 'A1'))).length;
  await lap('setFormula', () => wb.setCell('Ledger', 'B5', '=A5*3'));
  out.depAfterFormulaEdit = (await lap('dependentsAfterFormulaEdit', () => wb.dependents('Ledger', 'B5', 1))).length;
} else {
  const edit = await lap('setCell', () => wb.setCell('Data', 'C5', '1000.5'));
  out.changed = edit.changed.map((a) => `${a.sheet}!${a.ref}`);
  out.after = { D5: wb.getCell('Data', 'D5').value, E1: wb.getCell('Data', 'E1').value, B6: wb.getCell('Summary', 'B6').value, H2: wb.getCell('Summary', 'H2').value };
  out.dep1 = (await lap('dependents1', () => wb.dependents('Data', 'D7', 1))).length;
  out.depAll = (await lap('dependentsAll', () => wb.dependents('Data', 'C7'))).length;
  out.prec1 = (await lap('precedents1', () => wb.precedents('Summary', 'B1', 1))).length;
  out.precAll = (await lap('precedentsAll', () => wb.precedents('Summary', 'H2'))).length;
  await lap('setFormula', () => wb.setCell('Data', 'D7', '=C7*2'));
  out.depAfterFormulaEdit = (await lap('dependentsAfterFormulaEdit', () => wb.dependents('Data', 'D7', 1))).length;
}
const py = await lap('exportPython', () => wb.exportPython());
out.pythonBytes = py.length;
wb.close();
clearInterval(timer);
sample();
out.timings = t;
out.peakHeapMB = Math.round(peakHeap / 1048576);
out.heapLimitMB = Math.round(getHeapStatistics().heap_size_limit / 1048576);
// maxRSS is reported in kilobytes; it includes the native engine's memory.
out.maxRssMB = Math.round(process.resourceUsage().maxRSS / 1024);
console.log('RESULT ' + JSON.stringify(out));
