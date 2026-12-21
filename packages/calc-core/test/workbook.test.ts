import { join } from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { createCalcCore, type Workbook } from '../src/index.js';
import { MODEL } from './helpers/synthetic.js';
import { fx, tempDir } from './helpers/paths.js';

const core = createCalcCore();
const has = (list: Array<{ sheet: string; ref: string }>, sheet: string, ref: string) => list.some((a) => a.sheet === sheet && a.ref === ref);

describe('contract API on a synthetic multi-sheet workbook (milestone 3)', () => {
  let wb: Workbook;
  beforeAll(async () => {
    wb = await core.loadWorkbook(fx('synthetic', 'synthetic-model.xlsx'));
  });
  afterAll(() => wb.close());

  it('lists sheets with used ranges and formula counts', () => {
    const sheets = wb.getSheets();
    expect(sheets.map((s) => s.name)).toEqual(['Inputs', 'Calc', 'Report', 'Table']);
    const calc = sheets[1]!;
    expect(calc.usedRange).toBe('A1:C6');
    expect(calc.formulaCount).toBe(14);
    expect(calc.rowCount).toBe(6);
    expect(calc.columnCount).toBe(3);
  });

  it('reads computed values, formulas and types', () => {
    expect(wb.getCell('Calc', 'A2')).toMatchObject({ type: 'number', value: MODEL.total, formula: '=SUM(Inputs!B5:B9)' });
    expect(wb.getCell('Calc', 'B3')).toMatchObject({ value: 600, formula: '=Inputs!B7*2' });
    expect(wb.getCell('Calc', 'C3')).toMatchObject({ type: 'error', value: '#DIV/0!' });
    expect(wb.getCell('Calc', 'C2')).toMatchObject({ type: 'boolean', value: true });
    expect(wb.getCell('Report', 'A4').value).toBe('Total: 1500');
    expect(wb.getCell('Inputs', 'Z99')).toMatchObject({ type: 'empty', value: null });
    const grid = wb.getCells('Inputs', 'A1:B3');
    expect(grid.map((r) => r.map((c) => c.value))).toEqual([['Rate', 0.08], ['Years', 5], ['Principal', 10000]]);
  });

  it('editing an input recalculates cross-sheet dependents and reports them in changed', () => {
    const res = wb.setCell('Inputs', 'B5', '1100');
    const newTotal = MODEL.total - 100 + 1100;
    expect(wb.getCell('Calc', 'A2').value).toBe(newTotal);
    expect(wb.getCell('Report', 'A4').value).toBe(`Total: ${newTotal}`);
    for (const [s, r] of [['Inputs', 'B5'], ['Calc', 'A2'], ['Calc', 'A3'], ['Calc', 'B1'], ['Report', 'A1'], ['Report', 'A4'], ['Report', 'A5']] as const) {
      expect(has(res.changed, s, r), `${s}!${r} in changed`).toBe(true);
    }
    // cells that do not depend on B5 must not be reported
    expect(has(res.changed, 'Calc', 'C5')).toBe(false);
    expect(has(res.changed, 'Calc', 'B2')).toBe(false);
  });

  it('accepts formulas and text input, and reports precedents/dependents', () => {
    const res = wb.setCell('Calc', 'A3', '=A2*Rate*2');
    expect(wb.getCell('Calc', 'A3').value).toBeCloseTo((MODEL.total + 1000) * 0.16, 9);
    expect(has(res.changed, 'Report', 'A1')).toBe(true);
    expect(wb.getCell('Report', 'A8').value).toBe('no'); // Calc!B5/Total is now 0.4
    const t = wb.setCell('Table', 'B2', 'TWO');
    expect(wb.getCell('Calc', 'C6').value).toBe('TWO');
    expect(t.changed.map((a) => `${a.sheet}!${a.ref}`).sort()).toEqual(['Calc!C6', 'Table!B2']);
    expect(wb.precedents('Calc', 'A3', 1)).toEqual(expect.arrayContaining([{ sheet: 'Calc', ref: 'A2' }, { sheet: 'Inputs', ref: 'B1' }]));
    const deps = wb.dependents('Inputs', 'B1');
    expect(has(deps, 'Calc', 'A3')).toBe(true);
    expect(has(deps, 'Report', 'A1')).toBe(true);
    expect(has(deps, 'Calc', 'C5')).toBe(true);
    expect(has(wb.dependents('Inputs', 'B1', 1), 'Report', 'A1')).toBe(false);
  });

  it('lists defined names', () => {
    expect(wb.definedNames()).toEqual([
      { name: 'Rate', refersTo: 'Inputs!$B$1', scope: null },
      { name: 'Total', refersTo: 'Calc!$A$2', scope: null },
    ]);
  });

  it('saveAs writes a workbook that reloads with the edits', async () => {
    const out = join(tempDir(), 'saved.xlsx');
    wb.saveAs(out);
    const again = await core.loadWorkbook(out);
    expect(again.getCell('Inputs', 'B5').value).toBe(1100);
    expect(again.getCell('Calc', 'A2').value).toBe(MODEL.total + 1000);
    expect(again.getSheets().map((s) => s.name)).toEqual(['Inputs', 'Calc', 'Report', 'Table']);
    again.close();
  });
});

describe('iterative calculation (circular references)', () => {
  it('resolves a synthetic circular interest calculation like Excel iterative calc', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-circular.xlsx'));
    const interest = (0.1 * 1000) / (1 - 0.05);
    expect(wb.getCell('Loan', 'B3').value as number).toBeCloseTo(interest, 9);
    expect(wb.parityReport().counts.match).toBe(3);
    wb.setCell('Loan', 'B1', '2000');
    expect(wb.getCell('Loan', 'B3').value as number).toBeCloseTo((0.1 * 2000) / 0.95, 9);
    wb.close();
  });
});
