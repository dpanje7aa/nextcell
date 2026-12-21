import { describe, expect, it } from 'vitest';
import { createFakeCore } from '../../src/main/core/fakeCore';
import { tokenize, extractRefs } from '@shared/formulaLexer';
import { parseQualified, indexToCol, colToIndex } from '@shared/a1';

describe('a1 + lexer', () => {
  it('round-trips columns', () => {
    for (const n of [0, 25, 26, 701, 702]) expect(colToIndex(indexToCol(n))).toBe(n);
  });
  it('parses qualified refs', () => {
    expect(parseQualified("'My Sheet'!$B$2:C9")).toMatchObject({ sheet: 'My Sheet', text: 'B2:C9' });
    expect(parseQualified('Holdings!D10')).toMatchObject({ sheet: 'Holdings', text: 'D10' });
  });
  it('tokenizes refs, functions and names', () => {
    const t = tokenize("=SUM(Holdings!D2:D9)/'Inputs'!$B$2+FxRate");
    expect(t.filter((x) => x.type === 'ref').map((x) => [x.sheet, x.range])).toEqual([
      ['Holdings', 'D2:D9'],
      ['Inputs', 'B2'],
    ]);
    expect(t.find((x) => x.type === 'func')?.text).toBe('SUM');
    expect(t.find((x) => x.type === 'name')?.text).toBe('FxRate');
  });
  it('extracts distinct refs in order with the default sheet', () => {
    expect(extractRefs('=B4-Inputs!B5+B4', 'Summary').map((r) => `${r.sheet}!${r.range}`)).toEqual(['Summary!B4', 'Inputs!B5']);
  });
});

describe('fake calc core', () => {
  it('evaluates the canned workbook', async () => {
    const wb = await createFakeCore().loadWorkbook('/tmp/Portfolio.xlsx');
    expect(wb.getSheets().map((s) => s.name)).toEqual(['Inputs', 'Holdings', 'Monthly', 'Summary']);
    const nav = wb.getCell('Summary', 'B2');
    expect(nav.formula).toBe('=Holdings!D10');
    const expected = 1200 * 231.4 + 800 * 428.15 + 1500 * 138.2 + 950 * 241.9 + 1100 * 117.35 + 300 * 512.6 + 400 * 642.1 + 700 * 188.75;
    expect(nav.value).toBeCloseTo(expected, 6);
    expect(nav.formatted.startsWith('$')).toBe(true);
    expect(wb.getCell('Summary', 'B10').type).toBe('error'); // XIRR unsupported
    expect(wb.getCell('Holdings', 'E10').value).toBeCloseTo(1, 9);
  });

  it('recalculates dependents on setCell', async () => {
    const wb = await createFakeCore().loadWorkbook('/tmp/x.xlsx');
    const before = wb.getCell('Summary', 'B3').value as number;
    const res = wb.setCell('Inputs', 'B2', '1.2');
    expect(res.changed).toContainEqual({ sheet: 'Summary', ref: 'B3' });
    expect(res.changed).toContainEqual({ sheet: 'Inputs', ref: 'B2' });
    expect(wb.getCell('Summary', 'B3').value).toBeCloseTo((before * 1.08) / 1.2, 6);
  });

  it('traces precedents and dependents', async () => {
    const wb = await createFakeCore().loadWorkbook('/tmp/x.xlsx');
    expect(wb.precedents('Summary', 'B5')).toEqual([
      { sheet: 'Summary', ref: 'B4' },
      { sheet: 'Inputs', ref: 'B5' },
    ]);
    expect(wb.dependents('Inputs', 'B2')).toEqual([{ sheet: 'Summary', ref: 'B3' }]);
    const deep = wb.precedents('Summary', 'B4', 3).map((a) => `${a.sheet}!${a.ref}`);
    expect(deep).toContain('Holdings!F10');
    expect(deep).toContain('Holdings!E2');
  });

  it('reports parity issues and VBA', async () => {
    const wb = await createFakeCore().loadWorkbook('/tmp/x.xlsx');
    const p = wb.parityReport();
    expect(p.unsupportedFunctions).toEqual(['XIRR']);
    expect(p.counts.volatile).toBe(1);
    expect(p.counts.match).toBe(p.totalFormulaCells - p.issues.length);
    expect(wb.vbaInventory()[0].procedures.map((x) => x.classification)).toEqual(['udf', 'external']);
  });
});
