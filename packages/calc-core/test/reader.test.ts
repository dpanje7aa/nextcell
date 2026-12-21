import { execSync } from 'node:child_process';
import { describe, expect, it } from 'vitest';
import { cachedValueStats, rawCell, readXlsx } from '../src/xlsx/reader.js';
import { FIXTURES, fx } from './helpers/paths.js';

const allFixtures = execSync(`find "${FIXTURES}" -name "*.xls[xm]"`).toString().trim().split('\n').sort();

describe('independent xlsx reader (milestone 2)', () => {
  it('finds the fixtures', () => {
    expect(allFixtures.length).toBeGreaterThan(50);
  });

  it.each(allFixtures.map((f) => [f.slice(FIXTURES.length + 1), f]))('cached-value count equals raw <v> count: %s', (_name, file) => {
    const wb = readXlsx(file);
    for (const s of cachedValueStats(wb)) expect(s.cachedV, `${s.sheet}`).toBe(s.rawV);
  });

  it('reads values, types, shared strings, shared formulas and names (synthetic)', () => {
    const wb = readXlsx(fx('synthetic', 'synthetic-model.xlsx'));
    expect(wb.sheets.map((s) => s.name)).toEqual(['Inputs', 'Calc', 'Report', 'Table']);
    const calc = wb.sheets[1]!;
    expect(rawCell(wb.sheets[0]!, 'A1')?.cached).toEqual({ type: 'string', value: 'Rate' });
    expect(rawCell(calc, 'B3')?.formula).toBe('Inputs!B7*2'); // shared formula translated
    expect(rawCell(calc, 'B3')?.cached).toEqual({ type: 'number', value: 600 });
    expect(rawCell(calc, 'C1')?.cached).toEqual({ type: 'string', value: 'big' });
    expect(rawCell(calc, 'C2')?.cached).toEqual({ type: 'boolean', value: true });
    expect(rawCell(calc, 'C3')?.cached).toEqual({ type: 'error', value: '#DIV/0!' });
    expect(wb.definedNames.map((d) => d.name)).toEqual(['Rate', 'Total']);
    expect(wb.date1904).toBe(false);
  });

  it('reads date1904, iterative calc flag and external links', () => {
    expect(readXlsx(fx('external', 'ironcalc', 'DATE_AND_TIME', 'DATE_excel_1904.xlsx')).date1904).toBe(true);
    const d = readXlsx(fx('external', 'damodaran', 'capstru.xlsx'));
    expect(d.date1904).toBe(true);
    expect(d.calc.iterate).toBe(true);
    expect(readXlsx(fx('synthetic', 'synthetic-statuses.xlsx')).externalLinks).toEqual(['other-book.xlsx']);
  });

  it('finds the VBA project in .xlsm files', () => {
    expect(readXlsx(fx('external', 'apache-poi', 'testNames.xlsm')).vbaProject?.length).toBeGreaterThan(1000);
  });
});
