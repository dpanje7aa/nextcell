/**
 * Contract check of the REAL calc core (packages/calc-core, imported from its
 * TypeScript source) on test/fixtures/Portfolio.xlsx, against values computed
 * here from the fixture's inputs (see test/scripts/make-portfolio-xlsx.py),
 * not against the fake core.
 */
import { describe, expect, it } from 'vitest';
import { join } from 'node:path';
import { createCalcCore } from '@app/calc-core';

const XLSX = join(import.meta.dirname, '../fixtures/Portfolio.xlsx');
const TICKERS: [string, number, number, number][] = [
  ['AAPL', 1200, 231.4, 0.182], ['MSFT', 800, 428.15, 0.141], ['NVDA', 1500, 138.2, 0.553], ['JPM', 950, 241.9, 0.214],
  ['XOM', 1100, 117.35, 0.036], ['UNH', 300, 512.6, -0.067], ['LVMH', 400, 642.1, -0.094], ['TSM', 700, 188.75, 0.312],
];
const PORT = [0.021, -0.012, 0.034, 0.018, -0.026, 0.041, 0.012, -0.008, 0.027, 0.015, 0.031, 0.009];
const mv = TICKERS.map(([, s, p]) => s * p);
const NAV = mv.reduce((a, b) => a + b, 0);
const RET = mv.reduce((a, m, i) => a + (m / NAV) * TICKERS[i][3], 0);
const CUM = PORT.reduce((c, r, i) => (i === 0 ? r : (1 + c) * (1 + r) - 1), 0);

describe('real calc core on Portfolio.xlsx', () => {
  it('loads the workbook with independently computed values', async () => {
    const wb = await createCalcCore().loadWorkbook(XLSX);
    expect(wb.getSheets().map((s) => s.name)).toEqual(['Inputs', 'Holdings', 'Monthly', 'Summary']);
    expect(wb.getSheets().find((s) => s.name === 'Holdings')!.usedRange).toBe('A1:F10');
    const expected: [string, string, string, number][] = [
      ['Holdings', 'D10', '=SUM(D2:D9)', NAV],
      ['Holdings', 'E2', '=D2/$D$10', mv[0] / NAV],
      ['Holdings', 'F10', '=SUMPRODUCT(E2:E9,F2:F9)', RET],
      ['Monthly', 'D13', '=(1+D12)*(1+B13)-1', CUM],
      ['Summary', 'B2', '=Holdings!D10', NAV],
      ['Summary', 'B3', '=B2/Inputs!B2', NAV / 1.08],
      ['Summary', 'B4', '=Holdings!F10', RET],
      ['Summary', 'B5', '=B4-Inputs!B5', RET - 0.062],
      ['Summary', 'B6', '=B4-Inputs!B4', RET - 0.0075],
      ['Summary', 'B8', '=MAX(Holdings!D2:D9)', Math.max(...mv)],
    ];
    for (const [sheet, ref, formula, value] of expected) {
      const c = wb.getCell(sheet, ref);
      expect(c.formula?.replace(/\s/g, ''), `${sheet}!${ref} formula`).toBe(formula);
      expect(c.value as number, `${sheet}!${ref} value`).toBeCloseTo(value, 9);
    }
    expect(wb.definedNames().map((n) => n.name).sort()).toEqual(['FxRate', 'HoldingsTable', 'MonthlyReturns', 'TotalNAV']);
    for (const [sheet, ref, text] of [['Holdings', 'E2', '16.1%'], ['Holdings', 'F2', '18.2%'], ['Holdings', 'D10', '1,729,135'], ['Inputs', 'B2', '1.0800'], ['Monthly', 'B2', '2.1%']] as const)
      expect(wb.getCell(sheet, ref).formatted, `${sheet}!${ref}`).toBe(text);
    wb.close();
  });

  it('recalculates, traces and reports parity against the values saved in the file', async () => {
    const wb = await createCalcCore().loadWorkbook(XLSX);
    const p = wb.parityReport();
    expect(p.totalFormulaCells).toBeGreaterThan(40);
    expect(p.counts.match).toBe(p.totalFormulaCells - p.issues.length);
    expect(p.counts.mismatch).toBe(0);
    const res = wb.setCell('Inputs', 'B2', '1.2');
    expect(res.changed.map((a) => `${a.sheet}!${a.ref}`)).toEqual(expect.arrayContaining(['Inputs!B2', 'Summary!B3']));
    expect(wb.getCell('Summary', 'B3').value as number).toBeCloseTo(NAV / 1.2, 6);
    expect(wb.precedents('Summary', 'B5', 1).map((a) => `${a.sheet}!${a.ref}`).sort()).toEqual(['Inputs!B5', 'Summary!B4']);
    expect(wb.dependents('Inputs', 'B5', 1).map((a) => `${a.sheet}!${a.ref}`)).toEqual(['Summary!B5']);
    wb.close();
  });
});
