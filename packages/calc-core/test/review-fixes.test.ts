/**
 * Regression tests for the 2026-12-20 review findings. Each test fails on the old
 * behaviour (array cells unchecked, stale Python constants, silently dropped macro
 * sheets, non-atomic edits, lossy undo, IronCalc's number formatter, loose match
 * tolerance, unreported provenance).
 */
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { afterAll, describe, expect, it } from 'vitest';
import type { Workbook } from '../src/contract.js';
import { createCalcCore } from '../src/index.js';
import { formatValue } from '../src/format.js';
import { numbersMatch, numbersNearMatch } from '../src/values.js';
import type { WorkbookImpl } from '../src/workbook.js';
import { EXCEL_FORMAT_TABLE } from './data/excel-format-table.js';
import { fx, tempDir } from './helpers/paths.js';
import { buildXlsx, type SynthWorkbook } from './helpers/xlsx-builder.js';

const core = createCalcCore();
const dir = tempDir();
const open: Workbook[] = [];
let n = 0;
async function load(wb: SynthWorkbook, ext = 'xlsx'): Promise<Workbook> {
  const file = join(dir, `review-${n++}.${ext}`);
  writeFileSync(file, buildXlsx(wb));
  const w = await core.loadWorkbook(file);
  open.push(w);
  return w;
}
afterAll(() => { for (const w of open) w.close(); });

interface PyOut { cells: Array<{ sheet: string; ref: string; type: string; value: unknown }>; unsupported: Array<{ sheet: string; ref: string; reason: string }> }
function runPython(script: string, args: string[] = []): PyOut {
  const file = join(dir, `py-${n++}.py`);
  writeFileSync(file, script);
  return JSON.parse(execFileSync('python3', ['-I', file, ...args]).toString());
}
const addrs = (l: Array<{ sheet: string; ref: string }>) => l.map((a) => `${a.sheet}!${a.ref}`);

/** B1:B3 = {=A1:A3*2} with the given saved values, D2 = B2+B3. */
const arrayBook = (b: [number, number, number], d2 = b[1] + b[2]): SynthWorkbook => ({
  sheets: [{ name: 'S', cells: [
    { ref: 'A1', v: 1 }, { ref: 'A2', v: 2 }, { ref: 'A3', v: 3 },
    { ref: 'B1', f: 'A1:A3*2', array: 'B1:B3', v: b[0] }, { ref: 'B2', v: b[1] }, { ref: 'B3', v: b[2] },
    { ref: 'D2', f: 'B2+B3', v: d2 },
  ] }],
});

describe('1. every cell of an array formula is compared', () => {
  it('reports wrong saved values in non-top-left array cells (was 1/1 "all match")', async () => {
    // D2 = B2+B3 saved as 1554, consistent with the saved array values
    const wb = await load(arrayBook([2, 888, 666]));
    const r = wb.parityReport();
    expect(r.totalFormulaCells).toBe(4);
    expect(r.arrayCells).toBe(3);
    expect(r.counts.match).toBe(1);
    expect(r.counts.mismatch).toBe(3);
    const byRef = new Map(r.issues.map((i) => [i.ref, i]));
    expect(byRef.get('B2')).toMatchObject({ status: 'mismatch', cached: 888, computed: 4, formula: '=A1:A3*2' });
    expect(byRef.get('B2')!.detail).toContain('part of the array formula in B1 (B1:B3)');
    expect(byRef.get('B3')).toMatchObject({ status: 'mismatch', cached: 666, computed: 6 });
    // D2 reads B2:B3; its mismatch is traced to the array cell that caused it
    expect(byRef.get('D2')).toMatchObject({ status: 'mismatch', cached: 1554, computed: 10 });
    expect(byRef.get('D2')!.rootCause).toEqual({ sheet: 'S', ref: 'B2' });
  });

  it('counts correct array cells as matches, and exposes the array range', async () => {
    const wb = await load(arrayBook([2, 4, 6]));
    const r = wb.parityReport();
    expect(r.totalFormulaCells).toBe(4);
    expect(r.counts.match).toBe(4);
    expect(wb.getCell('S', 'B2')).toMatchObject({ value: 4, arrayRange: 'B1:B3' });
    expect(wb.getCell('S', 'B2').formula).toBeUndefined();
    expect(wb.getCell('S', 'B1')).toMatchObject({ formula: '=A1:A3*2', arrayRange: 'B1:B3' });
    expect(wb.getCell('S', 'A1').arrayRange).toBeUndefined();
  });

  it('dependents follow array outputs (A2 -> B1 array -> B2 -> D2)', async () => {
    const wb = await load(arrayBook([2, 4, 6]));
    expect(addrs(wb.dependents('S', 'A2'))).toEqual(['S!B1', 'S!B2', 'S!D2', 'S!B3']);
    expect(addrs(wb.precedents('S', 'D2', 1))).toEqual(['S!B2', 'S!B3']);
    const res = wb.setCell('S', 'A2', '100');
    expect(addrs(res.changed)).toEqual(['S!A2', 'S!B2', 'S!D2']);
    expect(wb.getCell('S', 'D2').value).toBe(206);
  });

  it('a legacy array larger than its result: Excel pads with #N/A, the engine differs, so it is a mismatch', async () => {
    const wb = await load({ sheets: [{ name: 'S', cells: [
      { ref: 'A1', v: 1 }, { ref: 'A2', v: 2 },
      { ref: 'B1', f: 'A1:A2*2', array: 'B1:B3', v: 2 }, { ref: 'B2', v: 4 }, { ref: 'B3', v: { error: '#N/A' } },
    ] }] });
    const r = wb.parityReport();
    expect(r.totalFormulaCells).toBe(3);
    const b3 = r.issues.find((i) => i.ref === 'B3');
    expect(b3?.status).toBe('mismatch');
    expect(b3?.cached).toBe('#N/A');
  });

  it('dynamic arrays: spill cells are compared, and a spill larger than the saved range is flagged', async () => {
    const wb = await load({ sheets: [{ name: 'S', cells: [
      { ref: 'A1', v: 3 }, { ref: 'A2', v: 1 }, { ref: 'A3', v: 2 }, { ref: 'A5', v: 5 },
      { ref: 'C1', f: '_xlfn._xlws.SORT(A1:A3)', array: 'C1:C3', dynamic: true, v: 1 }, { ref: 'C2', v: 777 }, { ref: 'C3', v: 3 },
      // saved when A5 was 3: Excel recorded E1:E3, the engine now spills 5 rows
      { ref: 'E1', f: '_xlfn.SEQUENCE(A5)', array: 'E1:E3', dynamic: true, v: 1 }, { ref: 'E2', v: 2 }, { ref: 'E3', v: 3 },
    ] }] });
    const r = wb.parityReport();
    const byRef = new Map(r.issues.map((i) => [i.ref, i]));
    expect(byRef.get('C2')).toMatchObject({ status: 'mismatch', cached: 777, computed: 2 });
    expect(byRef.has('C3')).toBe(false);
    expect(byRef.get('E1')?.status).toBe('mismatch');
    expect(byRef.get('E1')?.detail).toContain('extends below the range E1:E3');
    expect(r.totalFormulaCells).toBe(6);
  });

  it('real Excel arrays: MatrixFormulaEvalTestData counts every array cell', async () => {
    const wb = await core.loadWorkbook(fx('external', 'apache-poi', 'MatrixFormulaEvalTestData.xlsx'));
    const r = wb.parityReport();
    // 36 top-left formula cells + 230 other array cells, each compared on its own
    expect(r.totalFormulaCells).toBe(266);
    expect(r.arrayCells).toBe(262);
    expect(r.counts.match + r.counts.mismatch).toBe(266);
    // e.g. {=TRANSPOSE(B46)} over H46:J48: Excel repeats the single value, the engine returns #VALUE!
    expect(r.issues.find((i) => i.ref === 'I46')).toMatchObject({ status: 'mismatch', cached: 1, computed: '#VALUE!' });
    wb.close();
  });
});

describe('2. Python export never returns a stale constant', () => {
  it('array outputs and their dependents raise instead of using saved values', async () => {
    const wb = await load(arrayBook([2, 4, 6]));
    const script = wb.exportPython();
    const base = runPython(script);
    expect(base.cells.find((c) => c.ref === 'D2')).toBeUndefined();
    expect(base.unsupported.map((u) => u.ref).sort()).toEqual(['B1', 'B2', 'B3', 'D2']);
    const edited = runPython(script, ['--set', 'S!A2=100']);
    // was {"ref":"D2","value":10.0} while the engine gives 206
    expect(edited.cells.find((c) => c.ref === 'D2')).toBeUndefined();
    expect(edited.unsupported.find((u) => u.ref === 'D2')?.reason).toContain('array formula');
    // array outputs are formula cells: they cannot be overridden as inputs
    const file = join(dir, 'arr.py');
    writeFileSync(file, script);
    expect(() => execFileSync('python3', ['-I', file, '--set', 'S!B2=1'], { stdio: 'pipe' })).toThrow(/cannot override formula cell/);
  });

  it('formulas that read where a dynamic array can spill raise (the spill size can change after --set)', async () => {
    const wb = await load({ sheets: [{ name: 'S', cells: [
      { ref: 'A1', v: 3 }, { ref: 'A2', v: 1 }, { ref: 'A3', v: 2 },
      { ref: 'C1', f: '_xlfn.SEQUENCE(A1)', array: 'C1:C3', dynamic: true, v: 1 }, { ref: 'C2', v: 2 }, { ref: 'C3', v: 3 },
      // reads only below the saved spill range C1:C3: empty when saved, 4+5 once A1 is 5
      { ref: 'E1', f: 'SUM(C4:C10)', v: 0 }, { ref: 'E2', f: 'A1*2', v: 6 },
    ] }] });
    const py = runPython(wb.exportPython(), ['--set', 'S!A1=5']);
    expect(py.cells.map((c) => c.ref)).toEqual(['E2']);
    expect(py.unsupported.find((u) => u.ref === 'E1')?.reason).toMatch(/spill/);
    wb.setCell('S', 'A1', '5');
    expect(wb.getCell('S', 'E1').value).toBe(9);
  });

  it('a shared formula whose master is missing is an issue and never an input', async () => {
    const wb = await load({ sheets: [{ name: 'S', cells: [
      { ref: 'A1', v: 1 }, { ref: 'A2', f: '', shared: { si: 7 }, v: 50 }, { ref: 'B1', f: 'A2*2', v: 100 },
    ] }] });
    const r = wb.parityReport();
    expect(r.totalFormulaCells).toBe(2);
    expect(r.issues.find((i) => i.ref === 'A2')).toMatchObject({ status: 'unsupported-fn' });
    const py = runPython(wb.exportPython());
    expect(py.unsupported.map((u) => u.ref).sort()).toEqual(['A2', 'B1']);
    expect(() => wb.setCell('S', 'A2', '3')).toThrow(/master/);
  });

  it('a circular reference without iterative calculation raises instead of guessing 0', async () => {
    const wb = await load({ sheets: [{ name: 'S', cells: [{ ref: 'A1', f: 'B1+1', v: 0 }, { ref: 'B1', f: 'A1+1', v: 0 }, { ref: 'C1', f: 'A1*2', v: 0 }] }] });
    const py = runPython(wb.exportPython());
    expect(py.cells).toEqual([]);
    expect(py.unsupported.map((u) => u.ref).sort()).toEqual(['A1', 'B1', 'C1']);
  });
});

describe('3. macro, dialog and chart sheets are surfaced, not dropped', () => {
  const book: SynthWorkbook = {
    sheets: [
      { name: 'Data', cells: [{ ref: 'A1', v: 5 }, { ref: 'B1', f: 'A1*2', v: 10 }, { ref: 'C1', f: 'Macro1!A2*3', v: 3 }] },
      { name: 'Macro1', kind: 'macrosheet', state: 'hidden', cells: [{ ref: 'A1', f: 'A2*3', v: 999 }, { ref: 'A2', v: 1 }, { ref: 'A3', f: 'RETURN()', v: true }] },
      { name: 'Dialog1', kind: 'dialogsheet', cells: [] },
      { name: 'Chart1', kind: 'chartsheet', cells: [] },
    ],
  };

  it('lists them with counts, keeps them out of getSheets, and makes their formulas issues', async () => {
    const wb = await load(book, 'xlsm');
    expect(wb.getSheets().map((s) => s.name)).toEqual(['Data']);
    expect(wb.unsupportedSheets!()).toEqual([
      { name: 'Macro1', kind: 'macrosheet', state: 'hidden', formulaCount: 2, cellCount: 3 },
      { name: 'Dialog1', kind: 'dialogsheet', state: 'visible', formulaCount: 0, cellCount: 0 },
      { name: 'Chart1', kind: 'chartsheet', state: 'visible', formulaCount: 0, cellCount: 0 },
    ]);
    const r = wb.parityReport();
    // was total 1, all match
    expect(r.totalFormulaCells).toBe(4);
    expect(r.counts.match).toBe(1);
    expect(r.counts['unsupported-fn']).toBe(3);
    expect(r.unsupportedSheets?.map((s) => s.name)).toEqual(['Macro1', 'Dialog1', 'Chart1']);
    const c1 = r.issues.find((i) => i.sheet === 'Data' && i.ref === 'C1')!;
    expect(c1.status).toBe('unsupported-fn');
    expect(c1.detail).toContain('Excel 4 (XLM) macro sheet "Macro1"');
    const macro = r.issues.filter((i) => i.sheet === 'Macro1');
    expect(macro.map((i) => i.ref)).toEqual(['A1', 'A3']);
    expect(macro.every((i) => i.sheetNotLoaded && i.status === 'unsupported-fn')).toBe(true);
    const py = runPython(wb.exportPython());
    expect(py.unsupported.find((u) => u.ref === 'C1')?.reason).toContain('Macro1');
    expect(py.cells.map((c) => c.ref)).toEqual(['B1']);
  });
});

describe('4. setCell is atomic', () => {
  it('a refused write into an array leaves formula, graph and values untouched', async () => {
    const wb = await load(arrayBook([2, 4, 6]));
    expect(() => wb.setCell('S', 'B1', '7')).toThrow(/top-left cell of the array formula B1:B3/);
    expect(() => wb.setCell('S', 'B2', '7')).toThrow(/part of the array formula in B1/);
    expect(() => wb.setCell('S', 'B2', '')).toThrow(/part of the array formula/);
    expect(wb.getCell('S', 'B1').formula).toBe('=A1:A3*2');
    expect(wb.getSheets()[0]!.formulaCount).toBe(2);
    expect(addrs(wb.dependents('S', 'A1'))).toEqual(['S!B1', 'S!B2', 'S!D2', 'S!B3']);
    expect(addrs(wb.setCell('S', 'A1', '5').changed)).toEqual(['S!A1', 'S!B1']);
    expect(wb.getCell('S', 'B1').value).toBe(10);
    // a new formula for the whole array is accepted and keeps the array range
    wb.setCell('S', 'B1', '=A1:A3*10');
    expect([wb.getCell('S', 'B2').value, wb.getCell('S', 'D2').value]).toEqual([20, 50]);
  });

  it('an engine failure rolls back completely, including iterative-calculation state', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-circular.xlsx'));
    const impl = wb as unknown as WorkbookImpl;
    const engine = (wb as unknown as { engine: { setInput: (...a: unknown[]) => void } }).engine;
    const sheet = wb.getSheets()[0]!.name;
    const cells = () => wb.getCells(sheet, wb.getSheets()[0]!.usedRange!).flat().map((c) => [c.ref, c.value, c.formula]);
    const before = cells();
    const iterBefore = impl.hostIterationState();
    const formulaRef = before.find((c) => c[2])![0] as string;
    const orig = engine.setInput;
    engine.setInput = () => { throw new Error('engine refused'); };
    expect(() => wb.setCell(sheet, formulaRef, '=1+1')).toThrow('engine refused');
    engine.setInput = orig;
    expect(cells()).toEqual(before);
    expect(impl.hostIterationState().cutCells).toEqual(iterBefore.cutCells);
    expect(wb.parityReport().counts.match).toBe(3);
    wb.close();
  });
});

describe('5. typed undo with getCellState / restoreCellState', () => {
  const texts = ['00123', '1,000', 'TRUE', '5%', '=1+1', '#N/A', 'ISIN 0042'];
  it('restores text that looks like a number, boolean, percent, formula or error as text', async () => {
    const wb = await load({ sheets: [{ name: 'S', cells: texts.flatMap((t, i) => [{ ref: `A${i + 1}`, v: t, inline: true }, { ref: `B${i + 1}`, f: `ISTEXT(A${i + 1})`, v: true }]) }] });
    for (let i = 0; i < texts.length; i++) {
      const ref = `A${i + 1}`;
      const state = wb.getCellState!('S', ref);
      // States carry the number format too (IronCalc spells General "general").
      expect(state).toEqual({ kind: 'string', value: texts[i], numberFormat: 'general' });
      wb.setCell('S', ref, 'x');
      const res = wb.restoreCellState!('S', ref, state);
      expect(addrs(res.changed)[0]).toBe(`S!${ref}`);
      expect(wb.getCell('S', ref)).toMatchObject({ type: 'string', value: texts[i] });
      expect(wb.getCell('S', `B${i + 1}`).value).toBe(true);
    }
  });

  it('restores formulas exactly (with _xlfn prefixes), numbers, booleans, errors and emptiness', async () => {
    const wb = await load({ sheets: [{ name: 'S', cells: [
      { ref: 'A1', v: 1 }, { ref: 'A2', v: 2 }, { ref: 'A3', v: 4 },
      { ref: 'B1', f: '_xlfn.STDEV.S(A1:A3)', v: 1.5275252316519468 }, { ref: 'C1', v: true }, { ref: 'D1', f: 'C1', v: true },
    ] }] });
    const states = ['B1', 'A2', 'C1', 'E1'].map((r) => [r, wb.getCellState!('S', r)] as const);
    expect(states.map((s) => s[1])).toEqual([
      { kind: 'formula', formula: '=_xlfn.STDEV.S(A1:A3)' }, { kind: 'number', value: 2 }, { kind: 'boolean', value: true }, { kind: 'empty' },
    ].map((st) => ({ ...st, numberFormat: 'general' })));
    for (const [r] of states) wb.setCell('S', r, '7');
    for (const [r, st] of states) wb.restoreCellState!('S', r, st);
    expect(wb.getCell('S', 'B1')).toMatchObject({ formula: '=STDEV.S(A1:A3)', value: 1.5275252316519468 });
    expect(wb.getCellState!('S', 'B1')).toEqual({ kind: 'formula', formula: '=_xlfn.STDEV.S(A1:A3)', numberFormat: 'general' });
    expect(wb.getCell('S', 'C1')).toMatchObject({ type: 'boolean', value: true });
    expect(wb.getCell('S', 'E1').type).toBe('empty');
    wb.restoreCellState!('S', 'E1', { kind: 'error', value: '#DIV/0!' });
    expect(wb.getCell('S', 'E1')).toMatchObject({ type: 'error', value: '#DIV/0!' });
    expect(wb.getCellState!('S', 'E1')).toEqual({ kind: 'error', value: '#DIV/0!', numberFormat: 'general' });
    expect(() => wb.restoreCellState!('S', 'A1', { kind: 'error', value: 'oops' })).toThrow();
    expect(() => wb.restoreCellState!('S', 'A1', { kind: 'formula', formula: 'A2' })).toThrow();
    expect(wb.getCell('S', 'A1').value).toBe(1);
    expect(wb.parityReport().counts.match).toBe(2);
  });
});

describe('6. Excel-compatible number formatting', () => {
  it(`matches Excel on the value/format table (${EXCEL_FORMAT_TABLE.length} cases)`, () => {
    const fails: string[] = [];
    for (const c of EXCEL_FORMAT_TABLE) {
      const v = typeof c.value === 'number' ? { type: 'number' as const, value: c.value } : typeof c.value === 'boolean' ? { type: 'boolean' as const, value: c.value } : { type: 'string' as const, value: c.value };
      const out = formatValue(v, c.format, !!c.date1904);
      if (out.text !== c.excel || out.fallback) fails.push(`${JSON.stringify(c.format)} ${c.value}: excel ${JSON.stringify(c.excel)} got ${JSON.stringify(out.text)}${out.fallback ? ' (fallback)' : ''}`);
    }
    // One known difference, a leading space only: Excel's exact output for a fraction with a
    // zero integer part ("# ?/?" with 0.75) is not verified here; numfmt gives " 3/4".
    expect(fails).toEqual(['"# ?/?" 0.75: excel "3/4" got " 3/4"']);
    expect(EXCEL_FORMAT_TABLE.length).toBeGreaterThanOrEqual(60);
  });

  it('cells use it: rounding, fractions, 1904 dates; unrenderable formats fall back to General with a flag', async () => {
    const fmts = ['0%', '0.00', '# ?/?', '# ??/32', 'yyyy-mm-dd', '[DBNum1]0', 'yyyy-mm-dd'];
    const mk = (date1904: boolean) => ({
      date1904,
      numFmts: fmts,
      sheets: [{ name: 'S', cells: [
        { ref: 'A1', v: 0.125, s: 1 }, { ref: 'A2', v: 1.005, s: 2 }, { ref: 'A3', v: 1.5, s: 3 }, { ref: 'A4', v: 99.5, s: 4 },
        { ref: 'A5', v: 43538, s: 5 }, { ref: 'A6', v: 123, s: 6 }, { ref: 'A7', v: -5, s: 7 }, { ref: 'A8', f: 'A1*2', v: 0.25, s: 1 },
      ] }],
    });
    const wb = await load(mk(true));
    const f = (r: string) => wb.getCell('S', r);
    expect(['A1', 'A2', 'A3', 'A4', 'A5', 'A8'].map((r) => f(r).formatted)).toEqual(['13%', '1.01', '1 1/2', '99 16/32', '2023-03-15', '25%']);
    expect(f('A1').formatFallback).toBeUndefined();
    expect(f('A6')).toMatchObject({ formatted: '123', formatFallback: true });
    expect(f('A7')).toMatchObject({ formatted: '-5', formatFallback: true }); // negative date: Excel shows #####
    const wb1900 = await load(mk(false));
    expect(wb1900.getCell('S', 'A5').formatted).toBe('2019-03-14');
  });
});

describe('7. match tolerance', () => {
  it('separates cents on a billion and reports near-matches honestly', async () => {
    expect(numbersMatch(1_000_000_000, 1_000_000_000.99)).toBe(false);
    expect(numbersMatch(1_000_000_000, 1_000_000_000.01)).toBe(false);
    expect(numbersMatch(0.1 + 0.2, 0.3)).toBe(true);
    expect(numbersMatch(1e-17, 0)).toBe(true);
    expect(numbersNearMatch(1, 1 + 1e-10)).toBe(true);
    const wb = await load({ sheets: [{ name: 'S', cells: [
      { ref: 'A1', v: 1_000_000_000 }, { ref: 'A2', v: 1 },
      { ref: 'B1', f: 'A1*1', v: 1_000_000_000.99 }, { ref: 'B2', f: 'A2*1', v: 1.0000000001 }, { ref: 'B3', f: '0.1+0.2', v: 0.3 },
    ] }] });
    const r = wb.parityReport();
    expect(r.counts).toMatchObject({ match: 1, mismatch: 2 });
    // both were matches under the old relative 1e-9: $0.99 on $1bn is 9.9e-10
    expect(r.nearMatchCount).toBe(2);
    expect(r.issues.find((i) => i.ref === 'B1')).toMatchObject({ status: 'mismatch', nearMatch: true, cached: 1_000_000_000.99, computed: 1_000_000_000 });
    expect(r.issues.find((i) => i.ref === 'B2')).toMatchObject({ status: 'mismatch', nearMatch: true });
  });
});

describe('8. provenance of the values saved in the file', () => {
  it('real Excel file: saved by Excel, no caveats', async () => {
    const wb = await core.loadWorkbook(fx('external', 'damodaran', 'fcffsimpleginzu.xlsx'));
    expect(wb.provenance!()).toMatchObject({ application: 'Microsoft Macintosh Excel', fileVersionAppName: 'xl', savedByExcel: true, fullCalcOnLoad: false, caveats: [] });
    expect(wb.parityReport().provenance?.savedByExcel).toBe(true);
    wb.close();
  });

  it('other writers and fullCalcOnLoad are reported as caveats', async () => {
    const cells = [{ ref: 'A1', v: 1 }, { ref: 'B1', f: 'A1+1', v: 2 }];
    const lo = await load({ app: 'LibreOffice/7.6.4.1$Linux_X86_64', sheets: [{ name: 'S', cells }] });
    expect(lo.provenance!()).toMatchObject({ application: 'LibreOffice/7.6.4.1$Linux_X86_64', savedByExcel: false });
    expect(lo.parityReport().provenance!.caveats[0]).toContain('not Microsoft Excel');
    const fake = await load({ app: 'Microsoft Excel', fullCalcOnLoad: true, sheets: [{ name: 'S', cells }] });
    const p = fake.provenance!();
    expect(p.savedByExcel).toBe(false); // no fileVersion appName="xl" (e.g. openpyxl writes this Application name)
    expect(p.fullCalcOnLoad).toBe(true);
    expect(p.caveats.join(' ')).toContain('may be stale');
    const xl = await load({ app: 'Microsoft Macintosh Excel', appVersion: '16.0300', fileVersionApp: 'xl', sheets: [{ name: 'S', cells }] });
    expect(xl.provenance!()).toMatchObject({ savedByExcel: true, appVersion: '16.0300', caveats: [] });
    const none = await load({ noApp: true, sheets: [{ name: 'S', cells }] });
    expect(none.provenance!().caveats[0]).toContain('does not say which application');
  });
});

describe('re-checks: helper sheets and iteration seed', () => {
  it('hidden helper sheets never leak through getSheets, saveAs or the export', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-udf.xlsm'));
    wb.registerUdf('ADDTAX', (x) => (typeof x === 'number' ? x * 1.2 : '#VALUE!'));
    const circ = await core.loadWorkbook(fx('external', 'damodaran', 'fcffsimpleginzu.xlsx'));
    for (const w of [wb, circ]) {
      expect(w.getSheets().some((s) => s.name.startsWith('__calccore'))).toBe(false);
      expect(w.exportPython()).not.toContain('__calccore');
      const out = join(dir, `saved-${n++}.xlsx`);
      w.saveAs(out);
      const files = unzipSync(new Uint8Array(readFileSync(out)));
      expect(new TextDecoder().decode(files['xl/workbook.xml']!)).not.toContain('__calccore');
      expect(w.getSheets().some((s) => s.name.startsWith('__calccore'))).toBe(false);
    }
    expect((circ as unknown as WorkbookImpl).hostIterationState().cutCells.length).toBeGreaterThan(0);
    wb.close();
    circ.close();
  });

  it('circular-reference iteration starts from zero, not from the saved values', async () => {
    // A1 = B1, B1 = A1: every starting value is already a fixpoint, so the result shows the
    // seed. Seeding from the saved 1000 would report a false match.
    const wb = await load({ iterate: true, sheets: [{ name: 'S', cells: [{ ref: 'A1', f: 'B1', v: 1000 }, { ref: 'B1', f: 'A1', v: 1000 }] }] });
    expect((wb as unknown as WorkbookImpl).hostIterationState().cutCells.length).toBe(1);
    expect([wb.getCell('S', 'A1').value, wb.getCell('S', 'B1').value]).toEqual([0, 0]);
    expect(wb.parityReport().counts.mismatch).toBe(2);
  });
});
