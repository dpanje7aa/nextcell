import { describe, expect, it } from 'vitest';
import { createCalcCore } from '../src/index.js';
import { fx } from './helpers/paths.js';

const core = createCalcCore();

describe('parity report (milestone 4)', () => {
  it('a clean synthetic workbook matches on every formula cell', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-model.xlsx'));
    const r = wb.parityReport();
    expect(r.totalFormulaCells).toBe(24);
    expect(r.counts.match).toBe(24);
    expect(r.issues).toEqual([]);
    wb.close();
  });

  it('one corrupted cached formula value yields exactly one root-cause mismatch', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-model-corrupt-formula-cache.xlsx'));
    const r = wb.parityReport();
    expect(r.counts.mismatch).toBe(1);
    expect(r.rootCauses).toEqual([{ sheet: 'Calc', ref: 'A2' }]);
    const issue = r.issues.find((i) => i.status === 'mismatch')!;
    expect(issue).toMatchObject({ sheet: 'Calc', ref: 'A2', cached: 1501, computed: 1500 });
    expect(issue.rootCause).toBeUndefined();
    wb.close();
  });

  it('a corrupted input constant traces downstream mismatches back to the cells reading it', async () => {
    // Inputs!B3 says 20000 but every cached result was computed with 10000.
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-model-corrupt-input.xlsx'));
    const r = wb.parityReport();
    const mism = r.issues.filter((i) => i.status === 'mismatch');
    expect(mism.map((i) => `${i.sheet}!${i.ref}`).sort()).toEqual(['Calc!A1', 'Calc!C5', 'Report!A1', 'Report!A2']);
    expect(r.rootCauses).toEqual([{ sheet: 'Calc', ref: 'A1' }, { sheet: 'Calc', ref: 'C5' }]);
    expect(mism.find((i) => i.ref === 'A2' && i.sheet === 'Report')!.rootCause).toEqual({ sheet: 'Calc', ref: 'C5' });
    wb.close();
  });

  it('classifies volatile, external-link, unsupported-fn, no-cache and mismatch cells', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-statuses.xlsx'));
    const r = wb.parityReport();
    const status = (ref: string) => r.issues.find((i) => i.ref === ref)?.status ?? 'match';
    expect(status('A2')).toBe('volatile');
    expect(status('A3')).toBe('volatile');
    expect(status('A7')).toBe('volatile');
    expect(status('A4')).toBe('external-link');
    expect(status('A5')).toBe('unsupported-fn');
    expect(status('A9')).toBe('unsupported-fn');
    expect(status('A6')).toBe('no-cache');
    expect(status('A8')).toBe('match');
    expect(status('A10')).toBe('mismatch');
    expect(r.issues.find((i) => i.ref === 'A10')!.rootCause).toEqual({ sheet: 'Sheet1', ref: 'A9' });
    expect(r.unsupportedFunctions.sort()).toEqual(['MYUDF', 'STOCKHISTORY']);
    expect(r.counts).toEqual({ match: 1, mismatch: 1, 'no-cache': 1, volatile: 3, 'unsupported-fn': 2, 'external-link': 1 });
    wb.close();
  });

  it('after edits, parity is checked against a fresh copy of the file as loaded', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-model.xlsx'));
    wb.setCell('Inputs', 'B5', '999');
    expect(wb.parityReport().counts.match).toBe(24);
    wb.close();
  });
});

/**
 * External workbooks (real Excel output): parity measured, not assumed.
 * Damodaran workbooks use iterative calculation (circular references).
 */
describe('parity on external finance workbooks', () => {
  const cases: Array<[string, string[], number]> = [
    ['capstru.xlsx', ['damodaran', 'capstru.xlsx'], 1052],
    ['fcffginzu.xlsx', ['damodaran', 'fcffginzu.xlsx'], 894],
    ['fcffsimpleginzu.xlsx', ['damodaran', 'fcffsimpleginzu.xlsx'], 1231],
    // 3,087 formula cells plus the 62 other cells of its 16 array formulas, each compared on its own
    ['57181.xlsm', ['apache-poi', '57181.xlsm'], 3149],
  ];
  it.each(cases)('%s: every formula cell matches Excel cached values', async (_n, p, formulas) => {
    const wb = await core.loadWorkbook(fx('external', ...p));
    const r = wb.parityReport();
    expect(r.totalFormulaCells).toBe(formulas);
    expect(r.counts.match).toBe(formulas);
    wb.close();
  });
});
