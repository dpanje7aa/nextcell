import { describe, expect, it } from 'vitest';
import { DepGraph, feedbackCells, sccCycleMembers } from '../src/graph/depgraph.js';
import { createCalcCore, type Workbook } from '../src/index.js';
import { cellKey, formatCell, parseCell } from '../src/refs.js';
import type { WorkbookImpl } from '../src/workbook.js';
import { readXlsx } from '../src/xlsx/reader.js';
import { fx } from './helpers/paths.js';

const core = createCalcCore();

function rng(seed: number) {
  let s = seed >>> 0;
  return () => {
    s = (s * 1664525 + 1013904223) >>> 0;
    return s / 2 ** 32;
  };
}

function snapshot(wb: Workbook): Map<string, string> {
  const out = new Map<string, string>();
  for (const s of wb.getSheets()) {
    if (!s.usedRange) continue;
    for (const row of wb.getCells(s.name, s.usedRange)) for (const c of row) out.set(`${s.name}!${c.ref}`, `${c.type}:${String(c.value)}`);
  }
  return out;
}

describe('dependency graph (milestone 5)', () => {
  it('finds cycles and a feedback set that breaks them', () => {
    const edges: Record<string, string[]> = { a: ['b'], b: ['c'], c: ['a'], d: ['d'], e: ['a'] };
    const members = sccCycleMembers(Object.keys(edges), (k) => edges[k] ?? []);
    expect([...members].sort()).toEqual(['a', 'b', 'c', 'd']);
    const cut = new Set(feedbackCells(Object.keys(edges), (k) => edges[k] ?? []));
    const pruned = (k: string) => (edges[k] ?? []).filter((t) => !cut.has(t));
    expect(sccCycleMembers(Object.keys(edges), pruned).size).toBe(0);
  });

  it('tracks dependents through whole-column ranges', () => {
    const g = new DepGraph({ sheetNames: ['S'], names: [], tables: [] });
    g.setFormula(0, 1, 2, 'SUM(A:A)');
    g.setFormula(0, 1, 3, 'B1*2');
    const d = g.dependents([cellKey(0, 500, 1)]);
    expect([...d.keys()].sort()).toEqual([cellKey(0, 1, 2), cellKey(0, 1, 3)]);
  });

  const files: Array<[string, string[], number]> = [
    ['synthetic-model.xlsx', ['synthetic', 'synthetic-model.xlsx'], 25],
    ['fcffsimpleginzu.xlsx (external, circular)', ['external', 'damodaran', 'fcffsimpleginzu.xlsx'], 12],
    ['57181.xlsm (external)', ['external', 'apache-poi', '57181.xlsm'], 8],
  ];
  it.each(files)('randomized edits on %s: actual changes ⊆ changed ⊆ dependents', async (_n, p, edits) => {
    const file = fx(...p);
    const raw = readXlsx(file);
    const inputs: Array<[string, string, number]> = [];
    for (const s of raw.sheets) for (const c of s.cells.values()) {
      if (!c.formula && c.cached?.type === 'number') inputs.push([s.name, formatCell(c.row, c.col), c.cached.value as number]);
    }
    const wb = await core.loadWorkbook(file);
    const impl = wb as unknown as WorkbookImpl;
    const volatile = impl.volatileClosure();
    const sheetIdx = new Map(wb.getSheets().map((s) => [s.name, s.index]));
    const rand = rng(12345);
    let checkedChanges = 0;
    for (let i = 0; i < edits; i++) {
      const [sheet, ref, value] = inputs[Math.floor(rand() * inputs.length)]!;
      const before = snapshot(wb);
      const newValue = Math.round((value * (1 + rand()) + rand() * 10) * 1000) / 1000;
      const res = wb.setCell(sheet, ref, String(newValue));
      const after = snapshot(wb);
      const actual = new Set<string>();
      for (const [k, v] of after) if (before.get(k) !== v) actual.add(k);
      for (const k of before.keys()) if (!after.has(k)) actual.add(k);
      const changed = new Set(res.changed.map((a) => `${a.sheet}!${a.ref}`));
      // completeness: every cell whose value really changed is reported
      for (const k of actual) expect(changed.has(k), `${k} changed but not reported after editing ${sheet}!${ref}`).toBe(true);
      // soundness: every reported cell is the edited cell, a computed dependent, or volatile
      const { row, col } = parseCell(ref);
      const deps = impl.dependentKeys(sheetIdx.get(sheet)!, row, col);
      for (const a of res.changed) {
        const key = cellKey(sheetIdx.get(a.sheet)!, parseCell(a.ref).row, parseCell(a.ref).col);
        expect(key === cellKey(sheetIdx.get(sheet)!, row, col) || deps.has(key) || volatile.has(key), `${a.sheet}!${a.ref} reported but not a dependent of ${sheet}!${ref}`).toBe(true);
      }
      checkedChanges += actual.size;
    }
    expect(checkedChanges).toBeGreaterThan(0);
    wb.close();
  });
});
