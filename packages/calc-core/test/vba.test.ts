import { describe, expect, it } from 'vitest';
import { createCalcCore } from '../src/index.js';
import { decompress } from '../src/vba/ovba.js';
import { compressLiteral } from './helpers/vba-builder.js';
import { fx } from './helpers/paths.js';

const core = createCalcCore();

describe('VBA inventory (milestone 6)', () => {
  it('MS-OVBA decompression handles copy tokens (spec example 3.2.3)', () => {
    // "#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa" compressed example from MS-OVBA
    const hex = '01 2F B0 00 23 61 61 61 62 63 64 65 82 66 00 70 61 67 68 69 6A 01 38 08 61 6B 6C 00 30 6D 6E 6F 70 06 71 02 70 04 10 72 73 74 75 76 10 77 78 79 7A 00 3C';
    const bytes = Uint8Array.from(hex.split(' ').map((h) => parseInt(h, 16)));
    expect(new TextDecoder().decode(decompress(bytes))).toBe('#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa');
    const text = 'Attribute VB_Name = "Module1"\r\nFunction F(x)\r\n F = x\r\nEnd Function\r\n';
    expect(new TextDecoder().decode(decompress(compressLiteral(new TextEncoder().encode(text))))).toBe(text);
  });

  it('inventories a real .xlsm (Apache POI testNames.xlsm): UDFs used in cells, action macros', async () => {
    const wb = await core.loadWorkbook(fx('external', 'apache-poi', 'testNames.xlsm'));
    const mods = wb.vbaInventory();
    const m1 = mods.find((m) => m.name === 'Module1')!;
    expect(m1.kind).toBe('standard');
    expect(m1.source).toContain('myFunc = a & "abc"');
    const byName = Object.fromEntries(m1.procedures.map((p) => [p.name, p]));
    expect(byName.myFunc).toMatchObject({ kind: 'function', classification: 'udf' });
    expect(byName.myFunc!.usedIn).toEqual([{ sheet: 'Sheet1', ref: 'B1' }, { sheet: 'Sheet1', ref: 'A5' }]);
    expect(byName.myFunc2).toMatchObject({ classification: 'udf', usedIn: [{ sheet: 'Sheet1', ref: 'C1' }] });
    expect(byName.Macro1).toMatchObject({ kind: 'sub', classification: 'action' });
    expect(mods.find((m) => m.name === 'ThisWorkbook')?.kind).toBe('workbook');
    wb.close();
  });

  it('classifies udf / action / external on a SYNTHETIC .xlsm', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-udf.xlsm'));
    const mods = wb.vbaInventory();
    expect(mods.map((m) => [m.name, m.kind])).toEqual([['ThisWorkbook', 'workbook'], ['Module1', 'standard'], ['Module2', 'standard']]);
    const procs = Object.fromEntries(mods.flatMap((m) => m.procedures.map((p) => [p.name, p])));
    expect(procs.AddTax).toMatchObject({ kind: 'function', classification: 'udf', usedIn: [{ sheet: 'Sheet1', ref: 'B1' }, { sheet: 'Sheet1', ref: 'C1' }] });
    expect(procs.Helper!.classification).toBe('action');
    expect(procs.RefreshAll!.classification).toBe('action');
    expect(procs.EmailReport!.classification).toBe('external');
    expect(procs.EmailReport!.reasons.join(' ')).toMatch(/CreateObject/);
    expect(procs.Ticks!.classification).toBe('external'); // Declare'd DLL call
    expect(procs.ReadConfig!.classification).toBe('external'); // file I/O
    expect(procs.Rebuild!.classification).toBe('external'); // calls EmailReport
    expect(procs.Workbook_Open!.classification).toBe('action');
    wb.close();
  });

  it('returns an empty inventory for workbooks without VBA', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-model.xlsx'));
    expect(wb.vbaInventory()).toEqual([]);
    wb.close();
  });
});

describe('UDF shim (milestone 7)', () => {
  it('real .xlsm (testNames.xlsm): registering myFunc/myFunc2 turns their cells into parity matches', async () => {
    const wb = await core.loadWorkbook(fx('external', 'apache-poi', 'testNames.xlsm'));
    const before = wb.parityReport();
    const st = (r: typeof before, ref: string) => r.issues.find((i) => i.ref === ref && i.sheet === 'Sheet1')?.status ?? 'match';
    expect(st(before, 'B1')).toBe('unsupported-fn');
    wb.registerUdf('myFunc', (a) => `${String(a)}abc`);
    wb.registerUdf('myFunc2', (a) => `${String(a)}abc2`);
    expect(wb.getCell('Sheet1', 'B1').value).toBe('_abc');
    expect(wb.getCell('Sheet1', 'C1').value).toBe('_abc2');
    const after = wb.parityReport();
    expect(st(after, 'B1')).toBe('match');
    expect(st(after, 'C1')).toBe('match');
    expect(st(after, 'A5')).toBe('match');
    expect(st(after, 'A6')).toBe('unsupported-fn'); // crapName is not defined anywhere
    wb.close();
  });

  it('SYNTHETIC .xlsm: UDF nested in a formula, multi-cell dependents, and edits', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-udf.xlsm'));
    wb.registerUdf('AddTax', (x) => (x as number) * 1.2);
    const r = wb.parityReport();
    expect(r.counts.match).toBe(4);
    expect(wb.getCell('Sheet1', 'C1').value).toBeCloseTo(365, 9);
    const res = wb.setCell('Sheet1', 'A1', '200');
    expect(wb.getCell('Sheet1', 'B1').value).toBeCloseTo(240, 9);
    expect(wb.getCell('Sheet1', 'D1').value).toBeCloseTo(240 + 240 + 480 + 5, 9);
    expect(res.changed.map((a) => a.ref).sort()).toEqual(['A1', 'B1', 'C1', 'D1', 'E1']);
    wb.close();
  });
});
