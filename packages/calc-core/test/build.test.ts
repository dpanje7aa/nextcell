/**
 * Building workbooks in the app: new workbooks, editing operations (structure, bulk writes,
 * names, formatting, layout), atomicity, snapshots/clones, saving and the save preview.
 * Expected values are written here by hand (SYNTHETIC: the workbooks are built in the test).
 */
import { execFileSync } from 'node:child_process';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { beforeAll, describe, expect, it } from 'vitest';
import type { CellStyle, Workbook, WorkbookOp } from '../src/contract.js';
import { createCalcCore } from '../src/index.js';
import { canonicalFormula, renameSheetInFormula } from '../src/edit/formulaText.js';
import { formatCell } from '../src/refs.js';
import { packageProblems, xmlProblem } from '../src/xlsx/package.js';
import { fx, tempDir } from './helpers/paths.js';

const core = createCalcCore();
const dir = tempDir();
let n = 0;
const out = (name = 'wb') => join(dir, `${name}-${n++}.xlsx`);

const sortKeys = (v: unknown): unknown =>
  v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.keys(v).sort().map((k) => [k, sortKeys((v as Record<string, unknown>)[k])])) : Array.isArray(v) ? v.map(sortKeys) : v;
const stable = (v: unknown) => JSON.stringify(sortKeys(v));

/** Resolved styles of a range (style ids differ between workbooks; the styles must not). */
function styles(wb: Workbook, sheet: string, range: string): string[][] {
  const t = wb.workbookStyles!();
  const g = wb.getStyles!(sheet, range);
  for (const [id, s] of g.added ?? []) t.styles[id] = s;
  return g.ids.map((r) => r.map((id) => stable(t.styles[id] ?? {})));
}

/** Everything a user can see of a workbook, for before/after comparisons. */
function fingerprint(wb: Workbook): string {
  const parts: unknown[] = [wb.getSheets().map((s) => [s.name, s.usedRange, s.formulaCount])];
  for (const s of wb.getSheets()) {
    const range = `A1:${formatCell(Math.max(s.rowCount, 10), Math.max(s.columnCount, 6))}`;
    parts.push(wb.getCells(s.name, range).map((r) => r.map((c) => [c.type, c.value, c.formula ?? '', c.formatted])));
    parts.push(styles(wb, s.name, range));
    parts.push(sortKeys(wb.sheetLayout!(s.name)));
  }
  parts.push(wb.definedNames());
  return JSON.stringify(parts);
}

const apply = (wb: Workbook, ops: WorkbookOp[]) => wb.applyOps!(ops);

async function model(): Promise<Workbook> {
  const wb = await core.newWorkbook!();
  apply(wb, [
    { op: 'renameSheet', sheet: 'Sheet1', name: 'Inputs' },
    { op: 'writeRange', sheet: 'Inputs', range: 'A1:B4', inputs: [['Assumption', 'Value'], ['Revenue', 1000], ['Growth', '5%'], ['Margin', 0.25]] },
    { op: 'defineName', name: 'Revenue0', refersTo: 'Inputs!$B$2' },
    { op: 'defineName', name: 'Growth', refersTo: '=Inputs!$B$3' },
    { op: 'addSheet', name: 'Model Calc' },
    { op: 'writeRange', sheet: 'Model Calc', range: 'A1:C1', inputs: [['Year', 'Revenue', 'Profit']] },
    { op: 'writeRange', sheet: 'Model Calc', range: 'A2:A4', inputs: [[1], [2], [3]] },
    { op: 'writeRange', sheet: 'Model Calc', range: 'B2', inputs: [['=Revenue0']] },
    { op: 'fillFormula', sheet: 'Model Calc', range: 'B3:B4', formula: '=B2*(1+Growth)' },
    { op: 'fillFormula', sheet: 'Model Calc', range: 'C2:C4', formula: '=B2*Inputs!$B$4' },
    { op: 'formatRange', sheet: 'Model Calc', range: 'A1:C1', style: { font: { bold: true, color: '#FFFFFF' }, fill: '#1F4E79', hAlign: 'center' }, outline: { style: 'medium', color: '#000000' } },
    { op: 'formatRange', sheet: 'Model Calc', range: 'B2:C4', style: { numberFormat: '#,##0.00', border: { bottom: { style: 'thin', color: '#BFBFBF' } } } },
    { op: 'formatRange', sheet: 'Inputs', range: 'B2:B4', style: { fill: '#FFF2CC', font: { color: '#0000FF' } } },
    { op: 'setColumnWidths', sheet: 'Model Calc', columns: 'A:C', width: 14 },
    { op: 'setRowHeights', sheet: 'Model Calc', rows: '1', height: 24 },
    { op: 'writeRange', sheet: 'Inputs', range: 'D1', inputs: [['Model inputs (blue = typed)']] },
    { op: 'mergeCells', sheet: 'Inputs', range: 'D1:F1' },
    { op: 'freezePanes', sheet: 'Model Calc', rows: 1, columns: 1 },
  ]);
  return wb;
}

describe('new workbooks', () => {
  it('start with one empty sheet and claim no parity', async () => {
    const wb = await core.newWorkbook!();
    expect(wb.isNew).toBe(true);
    expect(wb.getSheets()).toEqual([{ name: 'Sheet1', index: 0, usedRange: null, rowCount: 0, columnCount: 0, formulaCount: 0 }]);
    const p = wb.parityReport();
    expect(p.basis).toBe('new');
    expect(p.totalFormulaCells).toBe(0);
    expect(Object.values(p.counts).every((x) => x === 0)).toBe(true);
    apply(wb, [{ op: 'writeRange', sheet: 'Sheet1', range: 'A1:A2', inputs: [[2], ['=A1*3']] }]);
    expect(wb.parityReport().basis).toBe('new');
    expect(wb.parityReport().totalFormulaCells).toBe(0);
    expect(wb.workbookStyles!().defaultFont).toEqual({ name: 'Calibri', size: 11, color: '#000000' });
    expect(wb.savePreview!().losses).toEqual([]);
  });
});

describe('editing operations', () => {
  let wb: Workbook;
  beforeAll(async () => {
    wb = await model();
  });

  it('bulk writes, fills, names and the dependency graph', () => {
    expect(wb.getSheets().map((s) => s.name)).toEqual(['Inputs', 'Model Calc']);
    const grid = wb.getCells('Model Calc', 'A1:C4');
    expect(grid.map((r) => r.map((c) => c.value))).toEqual([
      ['Year', 'Revenue', 'Profit'],
      [1, 1000, 250],
      [2, 1050, 262.5],
      [3, 1102.5, 275.625],
    ]);
    expect(grid[3]![1]!.formula).toBe('=B3*(1+Growth)');
    expect(grid[3]![2]!.formula).toBe('=B4*Inputs!$B$4');
    expect(grid[3]![2]!.formatted).toBe('275.63');
    expect(wb.getCell('Inputs', 'B3').formatted).toBe('5%');
    expect(wb.definedNames()).toEqual([
      { name: 'Revenue0', refersTo: 'Inputs!$B$2', scope: null },
      { name: 'Growth', refersTo: 'Inputs!$B$3', scope: null },
    ]);
    const deps = wb.dependents('Inputs', 'B3').map((a) => `${a.sheet}!${a.ref}`);
    expect(deps).toEqual(['Model Calc!B3', 'Model Calc!C3', 'Model Calc!B4', 'Model Calc!C4']);
    expect(wb.precedents('Model Calc', 'C4', 1).map((a) => `${a.sheet}!${a.ref}`)).toEqual(['Inputs!B4', 'Model Calc!B4']);
  });

  it('formatting shows immediately: style layer and layout', () => {
    const s = styles(wb, 'Model Calc', 'A1:C2');
    const head = JSON.parse(s[0]![0]!) as CellStyle;
    expect(head).toMatchObject({ fill: '#1F4E79', hAlign: 'center', font: { bold: true, color: '#FFFFFF', name: 'Calibri', size: 11 } });
    expect(head.border).toEqual({ top: { style: 'medium', color: '#000000' }, bottom: { style: 'medium', color: '#000000' }, left: { style: 'medium', color: '#000000' } });
    expect((JSON.parse(s[0]![1]!) as CellStyle).border).toEqual({ top: { style: 'medium', color: '#000000' }, bottom: { style: 'medium', color: '#000000' } });
    expect((JSON.parse(s[1]![1]!) as CellStyle).border).toEqual({ bottom: { style: 'thin', color: '#BFBFBF' } });
    const l = wb.sheetLayout!('Model Calc');
    expect(l.colWidths).toEqual([[1, 1, 98], [2, 2, 98], [3, 3, 98]]);
    expect(l.rowHeights).toEqual([[1, 32]]);
    expect([l.frozenRows, l.frozenCols]).toEqual([1, 1]);
    expect(wb.sheetLayout!('Inputs').merges).toEqual(['D1:F1']);
  });

  it('rename follows formulas, names, graph and the Python export', () => {
    const c = wb.clone!();
    c.applyOps!([{ op: 'renameSheet', sheet: 'Inputs', name: "Key Inputs (v2)" }]);
    expect(c.getCell('Model Calc', 'C2').formula).toBe("=B2*'Key Inputs (v2)'!$B$4");
    expect(c.definedNames()[0]).toEqual({ name: 'Revenue0', refersTo: "'Key Inputs (v2)'!$B$2", scope: null });
    expect(c.dependents('Key Inputs (v2)', 'B4', 1).map((a) => a.ref)).toEqual(['C2', 'C3', 'C4']);
    expect(c.getCell('Model Calc', 'C4').value).toBe(275.625);
    const py = c.exportPython();
    expect(py).toContain('Key Inputs (v2)');
    expect(py).not.toMatch(/'Inputs'/);
    c.close();
  });

  it('delete sheet refuses while referenced and re-keys everything after it', async () => {
    const c = wb.clone!();
    expect(() => c.applyOps!([{ op: 'deleteSheet', sheet: 'Inputs' }])).toThrow(/still used by 'Model Calc'!C2, 'Model Calc'!C3, 'Model Calc'!C4, the name Revenue0, the name Growth/);
    c.applyOps!([{ op: 'addSheet', name: 'Scratch' }, { op: 'addSheet', name: 'Tail' }, { op: 'writeRange', sheet: 'Tail', range: 'A1:A2', inputs: [[5], ["='Model Calc'!C4+A1"]] }]);
    c.applyOps!([{ op: 'deleteSheet', sheet: 'Scratch' }]);
    expect(c.getSheets().map((s) => s.name)).toEqual(['Inputs', 'Model Calc', 'Tail']);
    expect(c.getCell('Tail', 'A2').value).toBe(280.625);
    expect(c.dependents('Inputs', 'B4').map((a) => `${a.sheet}!${a.ref}`)).toContain('Tail!A2');
    c.applyOps!([{ op: 'writeRange', sheet: 'Inputs', range: 'B4', inputs: [[0.5]] }]);
    expect(c.getCell('Tail', 'A2').value).toBe(556.25);
    expect(() => c.applyOps!([{ op: 'deleteSheet', sheet: 'Model Calc' }])).toThrow(/Tail!A2/);
    c.close();
  });

  it('clear, delete name, unmerge, and refusals', () => {
    const c = wb.clone!();
    c.applyOps!([{ op: 'clearRange', sheet: 'Model Calc', range: 'C2:C4' }, { op: 'deleteName', name: 'growth' }, { op: 'unmergeCells', sheet: 'Inputs', range: 'E1' }]);
    expect(c.getCells('Model Calc', 'C2:C4').flat().map((x) => x.type)).toEqual(['empty', 'empty', 'empty']);
    expect(c.getCell('Model Calc', 'B3').value).toBe('#NAME?');
    expect(c.sheetLayout!('Inputs').merges).toEqual([]);
    expect(() => c.applyOps!([{ op: 'mergeCells', sheet: 'Model Calc', range: 'A1:B1' }])).toThrow(/hide the contents of B1/);
    expect(() => c.applyOps!([{ op: 'addSheet', name: 'inputs' }])).toThrow(/already a sheet/);
    expect(() => c.applyOps!([{ op: 'addSheet', name: 'a/b' }])).toThrow(/character/);
    expect(() => c.applyOps!([{ op: 'defineName', name: 'A1', refersTo: 'Inputs!$A$1' }])).toThrow(/cell reference/);
    expect(() => c.applyOps!([{ op: 'writeRange', sheet: 'Inputs', range: 'A1:B1', inputs: [['x']] }])).toThrow(/1 row of 2 values/);
    expect(() => c.applyOps!([{ op: 'writeRange', sheet: 'Inputs', range: 'A1', inputs: [['=SUM(A1:']] }])).toThrow(/could not be read/);
    expect(() => c.applyOps!([{ op: 'formatRange', sheet: 'Inputs', range: 'A1', style: { border: { top: { style: 'dashed', color: '#000000' } } } }])).toThrow(/border style/);
    expect(() => c.applyOps!([{ op: 'formatRange', sheet: 'Inputs', range: 'A1', style: { fill: 'red' } }])).toThrow(/colour/);
    expect(() => c.applyOps!([{ op: 'formatRange', sheet: 'Inputs', range: 'A:A', style: { fill: '#FF0000' } }])).toThrow(/at most 100,000/);
    expect(() => c.applyOps!([{ op: 'deleteSheet', sheet: 'Model Calc' }, { op: 'deleteSheet', sheet: 'Inputs' }])).toThrow(/at least one sheet|still used/);
    c.close();
  });

  it('is atomic: a failing operation leaves every part of the workbook as it was', () => {
    const c = wb.clone!();
    const before = fingerprint(c);
    const failing: WorkbookOp = { op: 'writeRange', sheet: 'Nope', range: 'A1', inputs: [['x']] };
    const batches: WorkbookOp[][] = [
      [{ op: 'addSheet', name: 'X' }, failing],
      [{ op: 'renameSheet', sheet: 'Inputs', name: 'In' }, failing],
      [{ op: 'writeRange', sheet: 'Inputs', range: 'B2', inputs: [[5]] }, failing],
      [{ op: 'fillFormula', sheet: 'Model Calc', range: 'D2:D4', formula: '=C2*2' }, failing],
      [{ op: 'clearRange', sheet: 'Model Calc', range: 'A1:C4' }, failing],
      [{ op: 'defineName', name: 'Growth', refersTo: 'Inputs!$B$4' }, failing],
      [{ op: 'deleteName', name: 'Growth' }, failing],
      [{ op: 'formatRange', sheet: 'Inputs', range: 'A1:B4', style: { fill: '#00FF00', numberFormat: '0.000' } }, failing],
      [{ op: 'setColumnWidths', sheet: 'Inputs', columns: 'A', width: 40 }, failing],
      [{ op: 'setRowHeights', sheet: 'Inputs', rows: '2:3', height: 40 }, failing],
      [{ op: 'mergeCells', sheet: 'Inputs', range: 'A10:C10' }, failing],
      [{ op: 'unmergeCells', sheet: 'Inputs', range: 'D1:F1' }, failing],
      [{ op: 'freezePanes', sheet: 'Inputs', rows: 3, columns: 0 }, failing],
      [{ op: 'addSheet', name: 'Y' }, { op: 'deleteSheet', sheet: 'Y' }, failing],
    ];
    for (const b of batches) {
      expect(() => c.applyOps!(b)).toThrow(/Operation 2 of|Operation 3 of/);
      expect(fingerprint(c)).toBe(before);
    }
    // and it still works afterwards
    c.applyOps!([{ op: 'writeRange', sheet: 'Inputs', range: 'B2', inputs: [[2000]] }]);
    expect(c.getCell('Model Calc', 'C4').value).toBe(551.25);
    c.close();
  });

  it('snapshots undo a batch exactly; clones are independent', () => {
    const c = wb.clone!();
    const before = fingerprint(c);
    const r = c.applyOps!([{ op: 'addSheet', name: 'Extra' }, { op: 'formatRange', sheet: 'Inputs', range: 'A1', style: { font: { italic: true } } }, { op: 'writeRange', sheet: 'Inputs', range: 'B2', inputs: [[1]] }], { returnUndo: true });
    expect(r.changed.map((a) => `${a.sheet}!${a.ref}`)).toEqual(['Inputs!B2', 'Model Calc!B2', 'Model Calc!C2', 'Model Calc!B3', 'Model Calc!C3', 'Model Calc!B4', 'Model Calc!C4']);
    const after = fingerprint(c);
    const back = c.restoreSnapshot!(r.undo!, { returnUndo: true });
    expect(fingerprint(c)).toBe(before);
    expect(back.changed.length).toBeGreaterThan(0);
    c.restoreSnapshot!(back.undo!);
    expect(fingerprint(c)).toBe(after);
    expect(fingerprint(wb)).not.toBe(after);
    c.close();
  });
});

describe('saving', () => {
  it('round-trips values, formulas, styles, layout and names; parity on reopen is 100%', async () => {
    const wb = await model();
    const p = out('model');
    wb.saveAs(p);
    const v = wb.verifySaved!(p);
    expect(v.mismatches).toEqual([]);
    expect(v.packageProblems).toEqual([]);
    expect(v.formulaCells).toBe(6);
    const files = unzipSync(new Uint8Array(readFileSync(p)));
    for (const [name, data] of Object.entries(files)) if (/\.(xml|rels)$/.test(name)) expect(xmlProblem(strFromU8(data)), name).toBeNull();
    expect(Object.keys(files).some((k) => k.endsWith('/'))).toBe(false);
    expect(strFromU8(files['xl/worksheets/sheet1.xml']!)).toContain('<mergeCell ref="D1:F1"/>');
    const re = await core.loadWorkbook(p);
    for (const s of ['Inputs', 'Model Calc']) {
      const a = wb.getCells(s, 'A1:F6'), b = re.getCells(s, 'A1:F6');
      expect(b.map((r) => r.map((c) => [c.value, c.formatted]))).toEqual(a.map((r) => r.map((c) => [c.value, c.formatted])));
      expect(b.map((r) => r.map((c) => (c.formula ? canonicalFormula(c.formula) : '')))).toEqual(a.map((r) => r.map((c) => (c.formula ? canonicalFormula(c.formula) : ''))));
      expect(styles(re, s, 'A1:F6')).toEqual(styles(wb, s, 'A1:F6'));
      const la = wb.sheetLayout!(s), lb = re.sheetLayout!(s);
      expect(sortKeys(lb)).toEqual(sortKeys(la));
    }
    expect(re.definedNames()).toEqual(wb.definedNames());
    const pr = re.parityReport();
    expect(pr.basis).toBe('file');
    expect(pr.totalFormulaCells).toBe(6);
    expect(pr.counts.match).toBe(6);
    expect(re.provenance!().caveats[0]).toMatch(/not Microsoft Excel/);
    expect(re.savePreview!().losses).toEqual([]);
  });

  it('replaces an existing file atomically, refuses .xlsm, and keeps the target on failure', async () => {
    const wb = await model();
    const p = out('replace');
    writeFileSync(p, 'not a workbook');
    wb.saveAs(p);
    expect((await core.loadWorkbook(p)).getCell('Model Calc', 'C4').value).toBe(275.625);
    expect(() => wb.saveAs(p.replace(/\.xlsx$/, '.xlsm'))).toThrow(/\.xlsx files only/);
    expect(() => wb.saveAs(join(dir, 'no-such-dir', 'x.xlsx'))).toThrow();
    expect(existsSync(join(dir, 'no-such-dir'))).toBe(false);
  });

  it('keeps iterative calculation and NextCell-computed values (circular model)', async () => {
    const wb = await core.loadWorkbook(fx('external', 'damodaran', 'fcffsimpleginzu.xlsx'));
    const p = out('circ');
    wb.saveAs(p);
    expect(strFromU8(unzipSync(new Uint8Array(readFileSync(p)))['xl/workbook.xml']!)).toMatch(/<calcPr[^>]*iterate="1"/);
    const re = await core.loadWorkbook(p);
    const pr = re.parityReport();
    expect(pr.counts.match).toBe(pr.totalFormulaCells);
    expect(re.getCell('Option value', 'B17').value).toBeCloseTo(wb.getCell('Option value', 'B17').value as number, 9);
  });

  it('previews exactly what a save drops for an opened file', async () => {
    const wb = await core.loadWorkbook(fx('external', 'damodaran', 'fcffsimpleginzu.xlsx'));
    const files = unzipSync(new Uint8Array(readFileSync(fx('external', 'damodaran', 'fcffsimpleginzu.xlsx'))));
    // Expected counts derived from the file's own XML.
    const comments = Object.entries(files).filter(([k]) => /^xl\/comments\d+\.xml$/.test(k)).reduce((s, [, v]) => s + (strFromU8(v).match(/<comment\b/g)?.length ?? 0), 0);
    const p = wb.savePreview!();
    const kinds = new Map(p.losses.map((l) => [l.kind, l]));
    expect(kinds.get('comments')?.count).toBe(comments);
    expect(kinds.get('tables')?.count).toBe(Object.keys(files).filter((k) => /^xl\/tables\/table\d+\.xml$/.test(k)).length);
    expect(kinds.has('data-validation')).toBe(true);
    expect(kinds.has('images')).toBe(true);
    expect(kinds.has('values')).toBe(false);
    expect(kinds.has('conditional-formats')).toBe(false); // the engine writes this file's one rule back
    expect(kinds.get('cell-formatting')?.examples?.[0]).toMatch(/fill #000000 → none/); // the table style's header
    expect(p.macroEnabled).toBe(false);
    const macro = await core.loadWorkbook(fx('external', 'apache-poi', 'SimpleMacro.xlsm'));
    const mp = macro.savePreview!();
    expect(mp.macroEnabled).toBe(true);
    expect(mp.losses.map((l) => l.kind)).toEqual(['vba']);
  });
});

describe('formula text helpers', () => {
  it('rename rewrites qualified refs, names and 3D refs only', () => {
    expect(renameSheetInFormula('=Data!A1+data!B2:C3+SUM(Other!A1)+Data!Rate', 'Data', 'My Data')).toBe("='My Data'!A1+'My Data'!B2:C3+SUM(Other!A1)+'My Data'!Rate");
    expect(renameSheetInFormula("=SUM(Data:Other!A1)+'it''s'!A1", "it's", 'x')).toBe('=SUM(Data:Other!A1)+x!A1');
    expect(renameSheetInFormula('="Data!A1"&A1', 'Data', 'X')).toBe('="Data!A1"&A1');
  });
  it('canonical form ignores spaces, parentheses, quoting, _xlfn. and spill syntax', () => {
    expect(canonicalFormula("=IF( (A1>0) ,'S'!B2 , _xlfn.CONCAT(\"a\"))")).toBe(canonicalFormula('=IF(A1>0,S!B2,CONCAT("a"))'));
    expect(canonicalFormula('=A1#')).toBe(canonicalFormula('=_xlfn.ANCHORARRAY(A1)'));
    expect(canonicalFormula('=A1+(B1-C1)')).not.toBe(canonicalFormula('=A1+B1-C1'));
    expect(canonicalFormula('=A1+(B1-C1)', { associative: true })).toBe(canonicalFormula('=A1+B1-C1', { associative: true }));
    expect(canonicalFormula('=A1-(B1-C1)', { associative: true })).not.toBe(canonicalFormula('=A1-B1-C1', { associative: true }));
  });
  it('package checks catch malformed XML and dangling parts', () => {
    expect(xmlProblem('<a><b></a>')).toMatch(/does not match/);
    expect(xmlProblem('<a x=1/>')).toMatch(/bad attributes/);
    expect(xmlProblem('<a>&nbsp;</a>')).toMatch(/unescaped/);
    expect(packageProblems({ 'x.xml': new TextEncoder().encode('<a/>') })).toContain('missing part xl/workbook.xml');
  });
});

// ------------------------------------------------------------------ randomized structural equivalence
function rng(seed: number) {
  let s = seed >>> 0;
  return () => {
    s = (s * 1664525 + 1013904223) >>> 0;
    return s / 2 ** 32;
  };
}

const quote = (name: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);

/**
 * Random batches of structural edits, bulk writes and names on a new workbook. After every batch
 * the incrementally maintained state (formulas, names, dependency graph, values) must equal a
 * fresh load of the saved file; a failing batch must change nothing; the Python export must
 * reproduce the engine's values.
 */
describe('randomized: incremental state after structural edits equals a fresh load', () => {
  const NAMES = ['Alpha', 'Beta Two', "Gam'ma", 'Delta', 'E5x', 'Zeta (z)'];
  for (const seed of [11, 29, 47]) {
    it(`seed ${seed}`, async () => {
      const rand = rng(seed);
      const pick = <T>(a: T[]) => a[Math.floor(rand() * a.length)]!;
      const wb = await core.newWorkbook!();
      let defined: string[] = [];
      const cell = () => formatCell(1 + Math.floor(rand() * 6), 1 + Math.floor(rand() * 4));
      const formula = (sheets: string[]) => {
        const terms: string[] = [];
        for (let i = 0, k = 1 + Math.floor(rand() * 3); i < k; i++) {
          const x = rand();
          const pre = rand() < 0.4 ? `${quote(pick(sheets))}!` : '';
          if (x < 0.4) terms.push(pre + cell());
          else if (x < 0.65) terms.push(`SUM(${pre}A1:${cell()})`);
          else if (x < 0.8 && defined.length) terms.push(pick(defined));
          else terms.push(String(Math.floor(rand() * 9)));
        }
        return '=' + terms.join(rand() < 0.5 ? '+' : '-');
      };
      let failures = 0, saves = 0;
      for (let step = 0; step < 30; step++) {
        const sheets = wb.getSheets().map((s) => s.name);
        const ops: WorkbookOp[] = [];
        for (let i = 0, k = 1 + Math.floor(rand() * 3); i < k; i++) {
          const x = rand();
          if (x < 0.12) ops.push({ op: 'addSheet', name: pick(NAMES) });
          else if (x < 0.22) ops.push({ op: 'renameSheet', sheet: pick(sheets), name: pick(NAMES) });
          else if (x < 0.3) ops.push({ op: 'deleteSheet', sheet: pick(sheets) });
          else if (x < 0.55) {
            const r = 1 + Math.floor(rand() * 5), c = 1 + Math.floor(rand() * 3);
            ops.push({ op: 'writeRange', sheet: pick(sheets), range: `${formatCell(r, c)}:${formatCell(r + 1, c)}`, inputs: [[rand() < 0.5 ? formula(sheets) : Math.round(rand() * 100)], [rand() < 0.5 ? formula(sheets) : String(Math.round(rand() * 100))]] });
          } else if (x < 0.65) ops.push({ op: 'fillFormula', sheet: pick(sheets), range: `C1:D${1 + Math.floor(rand() * 4)}`, formula: formula(sheets) });
          else if (x < 0.72) ops.push({ op: 'clearRange', sheet: pick(sheets), range: `A1:${cell()}` });
          else if (x < 0.84) {
            const nm = pick(['Rate', 'Base', 'Total_x']);
            ops.push({ op: 'defineName', name: nm, refersTo: `${quote(pick(sheets))}!$${cell().replace(/(\d+)/, '$$$1')}` });
          } else if (x < 0.9 && defined.length) ops.push({ op: 'deleteName', name: pick(defined) });
          else ops.push({ op: 'formatRange', sheet: pick(sheets), range: `A1:${cell()}`, style: { font: { bold: rand() < 0.5 }, fill: pick(['#FF0000', '#00FF00', null]) } });
        }
        const before = fingerprint(wb);
        try {
          wb.applyOps!(ops);
        } catch {
          failures++;
          expect(fingerprint(wb)).toBe(before);
          continue;
        }
        defined = wb.definedNames().map((d) => d.name);
        if (step % 5 !== 4) continue;
        // Compare with a fresh load of the saved file.
        const p = out(`rand-${seed}`);
        wb.saveAs(p);
        saves++;
        const re = await core.loadWorkbook(p);
        expect(re.getSheets().map((s) => s.name)).toEqual(wb.getSheets().map((s) => s.name));
        expect(re.definedNames().map((d) => [d.name, canonicalFormula(d.refersTo)])).toEqual(wb.definedNames().map((d) => [d.name, canonicalFormula(d.refersTo)]));
        for (const s of wb.getSheets()) {
          const a = wb.getCells(s.name, 'A1:E8'), b = re.getCells(s.name, 'A1:E8');
          for (let r = 0; r < 8; r++) {
            for (let c = 0; c < 5; c++) {
              const x = a[r]![c]!, y = b[r]![c]!;
              const at = `${s.name}!${x.ref} step ${step}`;
              expect(y.value, at).toEqual(x.value);
              expect(y.formula ? canonicalFormula(y.formula, { associative: true }) : '', at).toBe(x.formula ? canonicalFormula(x.formula, { associative: true }) : '');
              if (x.formula || rand() < 0.3) {
                const dep = (w: Workbook) => w.dependents(s.name, x.ref).map((d) => `${d.sheet}!${d.ref}`).sort();
                const pre = (w: Workbook) => w.precedents(s.name, x.ref).map((d) => `${d.sheet}!${d.ref}`).sort();
                expect(dep(wb), at).toEqual(dep(re));
                expect(pre(wb), at).toEqual(pre(re));
              }
            }
          }
        }
        re.close();
      }
      expect(failures).toBeGreaterThan(0);
      expect(saves).toBeGreaterThanOrEqual(4);
      // The Python export reproduces the engine's values after all those edits.
      const script = join(dir, `rand-${seed}.py`);
      writeFileSync(script, wb.exportPython());
      const py = JSON.parse(execFileSync('python3', ['-I', script], { maxBuffer: 1 << 26 }).toString()) as { cells: Array<{ sheet: string; ref: string; value: unknown }>; unsupported: unknown[] };
      let compared = 0;
      for (const c of py.cells) {
        const v = wb.getCell(c.sheet, c.ref);
        if (!v.formula) continue;
        compared++;
        if (typeof v.value === 'number') expect(c.value, `${c.sheet}!${c.ref}`).toBeCloseTo(v.value, 9);
        else if (v.type !== 'error') expect(c.value ?? null, `${c.sheet}!${c.ref}`).toEqual(v.value);
      }
      expect(compared).toBeGreaterThan(0);
      wb.close();
    });
  }
});
