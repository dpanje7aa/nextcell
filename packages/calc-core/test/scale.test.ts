/**
 * Scalability: large SYNTHETIC workbooks (cached values computed by the generator in
 * helpers/big-synthetic.ts) must load, verify and take an edit within a time budget,
 * in a child process whose V8 heap is capped at 1 GB.
 *
 * Measured on the development machine (Apple silicon), helpers/big-run.ts:
 *   running totals, 20,000 rows (60,003 formulas): load 3.8 s (3.4 s of it the engine's
 *     full recalculation), parity 0.16 s, setCell 3.5 s (engine), peak heap ~260 MB, max RSS ~600-730 MB.
 *     Before the range-based graph: out of memory at a 4 GB heap after 162 s.
 *   whole columns, 50,000 rows, 100 VLOOKUPs: load 5.4 s (engine), parity 0.14 s, setCell 5.0 s
 *     (engine), export 0.55 s, peak heap ~270 MB, max RSS ~670 MB. Before: parity 1.5 s,
 *     precedents (all levels) 3.8 s, Python export 10.5 s, peak heap ~530 MB.
 *     With 500 VLOOKUPs load is ~27 s, all inside the engine (~50 ms per exact VLOOKUP over 50,000 rows).
 */
import { spawnSync } from 'node:child_process';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import type { CellValue } from '../src/contract.js';
import { createCalcCore } from '../src/index.js';
import { runningTotalWorkbook, wholeColumnWorkbook } from './helpers/big-synthetic.js';
import { tempDir } from './helpers/paths.js';
import { buildXlsx, type SynthCell, type SynthWorkbook } from './helpers/xlsx-builder.js';

const pkg = join(import.meta.dirname, '..');
const HEAP_MB = 1024;
const BUDGET_MS = 10_000;
const RSS_BUDGET_MB = 1024;

interface RunResult {
  totalFormulaCells: number;
  counts: Record<string, number>;
  issues: unknown[];
  rootCauses: number;
  changedCount?: number;
  changed?: string[];
  after: Record<string, unknown>;
  dep1: number;
  depAll: number;
  prec1: number;
  precAll: number;
  depAfterFormulaEdit: number;
  pythonBytes: number;
  timings: Record<string, number>;
  peakHeapMB: number;
  heapLimitMB: number;
  maxRssMB: number;
}

function run(...args: string[]): RunResult {
  const file = join(tempDir(), `${args[0]}.xlsx`);
  const r = spawnSync(join(pkg, 'node_modules', '.bin', 'tsx'), [`--max-old-space-size=${HEAP_MB}`, join(pkg, 'test', 'helpers', 'big-run.ts'), args[0]!, args[1]!, file, ...args.slice(2)], {
    cwd: pkg,
    encoding: 'utf8',
    timeout: 110_000,
  });
  const line = r.stdout.split('\n').find((l) => l.startsWith('RESULT '));
  if (!line) throw new Error(`child failed (status ${r.status}, signal ${r.signal}):\n${r.stdout}\n${r.stderr}`);
  const res = JSON.parse(line.slice(7)) as RunResult;
  console.log(`${args.join(' ')}: ${JSON.stringify({ timings: res.timings, peakHeapMB: res.peakHeapMB, maxRssMB: res.maxRssMB })}`);
  return res;
}

function cached(wb: SynthWorkbook, sheet: string, ref: string): number {
  return wb.sheets.find((s) => s.name === sheet)!.cells.find((c) => c.ref === ref)!.v as number;
}

function checkBudgets(r: RunResult) {
  expect(r.heapLimitMB).toBeLessThanOrEqual(HEAP_MB + 128); // old space + young generation
  expect(r.timings.load! + r.timings.parity!).toBeLessThan(BUDGET_MS);
  expect(r.timings.setCell!).toBeLessThan(BUDGET_MS);
  for (const q of ['dependents1', 'dependentsAll', 'precedents1', 'precedentsAll', 'dependentsAfterFormulaEdit']) expect(r.timings[q]!, q).toBeLessThan(1000);
  expect(r.timings.exportPython!).toBeLessThan(5000);
  expect(r.maxRssMB).toBeLessThan(RSS_BUDGET_MB);
}

describe('scalability on large synthetic workbooks (1 GB heap cap)', () => {
  it('20,000 running-total rows (=SUM(A$1:An), O(n^2) covered cells)', () => {
    const n = 20000;
    const r = run('running', String(n));
    const spec = runningTotalWorkbook(n);
    expect(r.totalFormulaCells).toBe(3 * n + 3);
    expect(r.counts.match).toBe(r.totalFormulaCells);
    expect(r.issues).toEqual([]);
    // A1 went from -12.75 to 1000: A1, B1, every C and D, Summary!A1 and A2 change (A3 stays 0)
    const delta = 1000 - -12.75;
    expect(r.changedCount).toBe(2 * n + 4);
    expect(r.after).toEqual({ C: spec.expect.lastC! + 2 * delta, D: spec.expect.lastD! + delta, S1: spec.expect.sumC! + 2 * delta * n, S3: 0 });
    expect(r.dep1).toBe(n + 1); // B1 and every D
    expect(r.depAll).toBe(n + 2); // every C, Summary!A1 and A3
    expect(r.prec1).toBe(n);
    expect(r.precAll).toBe(3 * n);
    expect(r.depAfterFormulaEdit).toBe(n - 4); // C5..Cn read B5
    checkBudgets(r);
  });

  it('50,000 rows with whole-column SUMIFS / COUNTIFS / VLOOKUP', () => {
    const n = 50000, lookups = 100;
    const r = run('wholecol', String(n), String(lookups));
    const spec = wholeColumnWorkbook(n, lookups);
    expect(r.totalFormulaCells).toBe(n + 1 + 40 * 2 + lookups * 2 + 2);
    expect(r.counts.match).toBe(r.totalFormulaCells);
    expect(r.issues).toEqual([]);
    // Data!C5 (category 5) went from 5.5 to 1000.5, so D5 goes from 8.25 to 1500.75
    expect(r.changed).toEqual(['Data!C5', 'Data!E1', 'Data!D5', 'Summary!B6']);
    const d = 1500.75 - 8.25;
    expect(r.after).toEqual({ D5: 1500.75, E1: cached(spec, 'Data', 'E1') + d, B6: cached(spec, 'Summary', 'B6') + d, H2: 0 });
    expect(r.dep1).toBe(1 + 40 + lookups); // E1, every SUMIFS over D:D, every VLOOKUP over A:D
    expect(r.depAll).toBe(1 + 1 + 40 + 2 * lookups + 2);
    expect(r.prec1).toBe(2 * n + 1); // D:D and B:B clipped to the used rows, plus A1
    expect(r.precAll).toBe(3 * n + 40 + 40 + 1);
    expect(r.depAfterFormulaEdit).toBe(1 + 40 + lookups);
    checkBudgets(r);
  });

  it('a model-shaped workbook of 464,000 formulas loads and verifies inside a 640 MB heap', () => {
    // 8 sheets x 1,000 rows x 60 monthly columns rolling forward, linked sheet to sheet
    // (scripts/profile-load.ts). Before the byte scanner and the compact formula records this
    // needed about 1 GB of heap; it now retains about 325 MB. Measured: read 0.3 s, engine 0.7 s,
    // graph + first recalculation 1.1 s, verification 0.6 s, one edit 0.14 s.
    const file = join(tempDir(), 'model.xlsx');
    const r = spawnSync(join(pkg, 'node_modules', '.bin', 'tsx'), ['--max-old-space-size=640', join(pkg, 'scripts', 'profile-load.ts'), '8', '1000', '60', file], { cwd: pkg, encoding: 'utf8', timeout: 110_000 });
    const line = r.stdout.split('\n').find((l) => l.startsWith('RESULT '));
    if (!line) throw new Error(`child failed (status ${r.status}, signal ${r.signal}):\n${r.stdout.slice(-2000)}\n${r.stderr.slice(-2000)}`);
    const res = JSON.parse(line.slice(7)) as { timings: Record<string, number>; formulas: number; match: number; maxRssMB: number };
    console.log(`model 8x1000x60: ${line.slice(7)}`);
    expect(res.formulas).toBe(8 * 1000 * 58);
    expect(res.match).toBe(res.formulas);
    const t = res.timings;
    expect(t['reader: XML -> raw cells']! + t['engine: IronCalc fromXlsx']! + t['host: graph + first full recalc']! + t['parity report']!).toBeLessThan(BUDGET_MS);
    expect(t['setCell (one input)']!).toBeLessThan(2000);
    expect(t.getSheets!).toBeLessThan(1000);
  });

  it('a UDF reading whole columns gets them clipped to the used range', async () => {
    const cells: SynthCell[] = [];
    for (let r = 1; r <= 1000; r++) cells.push({ ref: `A${r}`, v: r }, { ref: `B${r}`, v: 1 });
    cells.push({ ref: 'D1', f: 'MYSUM(A:B)', v: 501500 });
    const file = join(tempDir(), 'udf-columns.xlsm');
    writeFileSync(file, buildXlsx({ sheets: [{ name: 'S', cells }] }));
    const wb = await createCalcCore().loadWorkbook(file);
    let shape = '';
    const t0 = performance.now();
    wb.registerUdf('MYSUM', (a) => {
      const rows = a as unknown as CellValue[][];
      shape = `${rows.length}x${rows[0]!.length}`;
      return rows.flat().reduce<number>((acc, x) => acc + (typeof x === 'number' ? x : 0), 0);
    });
    wb.setCell('S', 'A5', '105');
    expect(performance.now() - t0).toBeLessThan(500); // was ~0.7 s per pass for 2 x 1,048,576 cells
    expect(shape).toBe('1000x2');
    expect(wb.getCell('S', 'D1').value).toBe(501600);
    wb.close();
  });
});
