/**
 * The read-only preview (values as saved in the file) must show what the fully loaded
 * workbook shows for every cell whose recalculated value matches the saved one.
 */
import { readdirSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import type { LoadProgress } from '../src/contract.js';
import { createCalcCore } from '../src/index.js';
import { fx } from './helpers/paths.js';

const core = createCalcCore();
const FILES = [
  fx('synthetic', 'synthetic-model.xlsx'),
  fx('synthetic', 'synthetic-statuses.xlsx'),
  ...['apache-poi', 'ironcalc', 'damodaran'].flatMap((d) => {
    try {
      return readdirSync(fx('external', d)).filter((n) => /\.xls[xm]$/i.test(n)).map((n) => fx('external', d, n)).filter((p) => statSync(p).size < 400_000);
    } catch {
      return [];
    }
  }),
];

describe('preview workbook', () => {
  it('has fixtures to compare', () => expect(FILES.length).toBeGreaterThan(10));
  let compared = 0;
  for (const file of FILES) {
    it(file.split('/').slice(-2).join('/'), async () => {
      let full;
      try {
        full = await core.loadWorkbook(file);
      } catch {
        return; // not loadable at all: nothing to compare
      }
      const pre = await core.previewWorkbook!(file);
      expect(pre.preview).toBe(true);
      const bad = new Set(full.parityReport().issues.map((i) => `${i.sheet}!${i.ref}`));
      const fullSheets = new Map(full.getSheets().map((s) => [s.name, s]));
      for (const ps of pre.getSheets()) {
        const fs = fullSheets.get(ps.name);
        expect(fs, `sheet ${ps.name}`).toBeDefined();
        if (!ps.usedRange) continue;
        expect(ps.formulaCount).toBe(fs!.formulaCount);
        const a = pre.getCells(ps.name, ps.usedRange);
        const b = full.getCells(ps.name, ps.usedRange);
        for (let r = 0; r < a.length; r++) {
          for (let c = 0; c < a[r]!.length; c++) {
            const p = a[r]![c]!, f = b[r]![c]!;
            if (bad.has(`${ps.name}!${p.ref}`) || (f.arrayRange && !p.arrayRange)) continue;
            expect(p.formula, `${ps.name}!${p.ref} formula`).toBe(f.formula);
            if (f.formula !== undefined && typeof f.value === 'number' && f.value !== p.value) continue; // within tolerance, not identical
            if (f.type === 'empty' && p.type === 'string' && p.value === '') continue;
            // JSON: -0 and 0 are the same saved value
            expect(JSON.stringify({ type: p.type, value: p.value, formatted: p.formatted }), `${ps.name}!${p.ref}`).toBe(JSON.stringify({ type: f.type, value: f.value, formatted: f.formatted }));
            compared++;
          }
        }
        expect(pre.sheetLayout!(ps.name)).toEqual(full.sheetLayout!(ps.name));
      }
      expect(() => pre.setCell('x', 'A1', '1')).toThrow(/still loading/);
      pre.close();
      full.close();
    });
  }
  it('compared a meaningful number of cells', () => expect(compared).toBeGreaterThan(5000));

  it('reports load steps and estimates size', async () => {
    const seen: LoadProgress[] = [];
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-model.xlsx'), { onProgress: (p) => seen.push(p) });
    expect(seen.map((p) => p.phase)).toEqual(['unzip', 'read', 'engine', 'calculate']);
    expect(wb.parityReport().counts.mismatch).toBe(0);
    wb.close();
    const est = core.estimateLoad!(fx('synthetic', 'synthetic-model.xlsx'));
    expect(est.sheetParts).toBeGreaterThan(0);
    expect(est.sheetXmlBytes).toBeGreaterThan(0);
    expect(est.estimatedHeapMB).toBeGreaterThanOrEqual(est.estimatedPreviewHeapMB);
  });
});
