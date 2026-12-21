/**
 * Randomized equivalence: the range-based dependency graph must give exactly the
 * answers of a brute-force reference that expands every range to its cells and
 * materialises every cell-to-cell edge (the previous implementation's model).
 */
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { compareKeys, DepGraph } from '../src/graph/depgraph.js';
import { Coverage } from '../src/graph/ranges.js';
import { createCalcCore } from '../src/index.js';
import { cellKey, formatCell, parseKey } from '../src/refs.js';
import { tempDir } from './helpers/paths.js';
import { buildXlsx, type SynthCell } from './helpers/xlsx-builder.js';

function rng(seed: number) {
  let s = seed >>> 0;
  return () => {
    s = (s * 1664525 + 1013904223) >>> 0;
    return s / 2 ** 32;
  };
}

const SHEETS = ['S1', 'S2'];
const ROWS = 9;
const COLS = 5;

/** Random formula over a small grid: single refs, ranges, whole columns/rows, other sheet, dynamic. */
function randomFormula(rand: () => number): string {
  const pick = (n: number) => 1 + Math.floor(rand() * n);
  const cell = () => formatCell(pick(ROWS), pick(COLS));
  const range = () => {
    const r1 = pick(ROWS), r2 = pick(ROWS), c1 = pick(COLS), c2 = pick(COLS);
    return `${formatCell(Math.min(r1, r2), Math.min(c1, c2))}:${formatCell(Math.max(r1, r2), Math.max(c1, c2))}`;
  };
  const sheet = () => (rand() < 0.25 ? `${SHEETS[Math.floor(rand() * SHEETS.length)]}!` : '');
  const terms: string[] = [];
  const nTerms = 1 + Math.floor(rand() * 3);
  for (let i = 0; i < nTerms; i++) {
    const x = rand();
    if (x < 0.4) terms.push(sheet() + cell());
    else if (x < 0.75) terms.push(`SUM(${sheet()}${range()})`);
    else if (x < 0.85) { const c = formatCell(1, pick(COLS)).replace(/\d+/, ''); terms.push(`SUM(${sheet()}${c}:${c})`); }
    else if (x < 0.92) { const r = pick(ROWS); terms.push(`SUM(${sheet()}${r}:${r})`); }
    else if (x < 0.96) terms.push(`OFFSET(${cell()},1,0)`);
    else terms.push('NOW()');
  }
  return terms.join('+');
}

/** Brute-force model: every area expanded to grid cells, explicit edge lists. */
class Reference {
  constructor(private g: DepGraph) {}
  private cellsOf(a: { sheet: number; r1: number; r2: number; c1: number; c2: number }): string[] {
    const out: string[] = [];
    // the grid is the only place cells exist in these tests; whole columns/rows clip to it
    for (let r = a.r1; r <= Math.min(a.r2, ROWS + 2); r++) for (let c = a.c1; c <= Math.min(a.c2, COLS + 2); c++) out.push(cellKey(a.sheet, r, c));
    return out;
  }
  directDependents(k: string): Set<string> {
    const out = new Set<string>();
    for (const f of this.g.formulaKeys()) for (const a of this.g.info(f)!.areas) if (this.cellsOf(a).includes(k)) out.add(f);
    for (const d of this.g.dynamicCells) if (d !== k) out.add(d);
    return out;
  }
  dependents(starts: string[], depth = Infinity): Map<string, number> {
    const dist = new Map<string, number>();
    let frontier = starts;
    let level = 0;
    while (frontier.length && level < depth) {
      level++;
      const next: string[] = [];
      for (const k of frontier) for (const d of this.directDependents(k)) if (!dist.has(d)) { dist.set(d, level); next.push(d); }
      frontier = next;
    }
    return dist;
  }
  formulaPrecedents(k: string): string[] {
    const out = new Set<string>();
    for (const a of this.g.info(k)!.areas) for (const c of this.cellsOf(a)) if (this.g.has(c)) out.add(c);
    return [...out];
  }
  /** The previous implementation: Kahn's algorithm (FIFO) over materialised edges + SCC for cycles. */
  topoOrder(): { order: string[]; cyclic: Set<string> } {
    const keys = [...this.g.formulaKeys()];
    const preds = new Map<string, string[]>();
    const indeg = new Map<string, number>();
    const succ = new Map<string, string[]>();
    for (const k of keys) {
      const p = this.formulaPrecedents(k);
      preds.set(k, p);
      indeg.set(k, p.length);
      for (const q of p) { let l = succ.get(q); if (!l) succ.set(q, (l = [])); l.push(k); }
    }
    const queue = keys.filter((k) => indeg.get(k) === 0);
    const order: string[] = [];
    for (let i = 0; i < queue.length; i++) {
      const k = queue[i]!;
      order.push(k);
      for (const d of succ.get(k) ?? []) {
        const v = indeg.get(d)! - 1;
        indeg.set(d, v);
        if (v === 0) queue.push(d);
      }
    }
    const done = new Set(order);
    const rest = keys.filter((k) => !done.has(k));
    // cycle members: reachable from themselves through not-done cells
    const cyclic = new Set<string>();
    for (const k of rest) {
      const seen = new Set<string>();
      const stack = [...preds.get(k)!.filter((p) => !done.has(p))];
      while (stack.length) {
        const x = stack.pop()!;
        if (x === k) { cyclic.add(k); break; }
        if (seen.has(x)) continue;
        seen.add(x);
        for (const p of preds.get(x)!) if (!done.has(p)) stack.push(p);
      }
    }
    rest.sort(compareKeys);
    return { order: [...order, ...rest], cyclic };
  }
}

const sorted = (m: Map<string, number>) => [...m.entries()].sort((a, b) => compareKeys(a[0], b[0]));

describe('range-based dependency graph equals the brute-force cell-expanded graph', () => {
  it('on 60 random workbooks with random edits', () => {
    for (let seed = 1; seed <= 60; seed++) {
      const rand = rng(seed * 7919);
      const g = new DepGraph({ sheetNames: SHEETS, names: [], tables: [] });
      const ref = new Reference(g);
      const all: Array<[number, number, number]> = [];
      for (let s = 0; s < SHEETS.length; s++) for (let r = 1; r <= ROWS; r++) for (let c = 1; c <= COLS; c++) all.push([s, r, c]);
      const density = 0.2 + rand() * 0.5;
      for (const [s, r, c] of all) if (rand() < density) g.setFormula(s, r, c, randomFormula(rand));
      for (let round = 0; round < 3; round++) {
        const ctx = `seed ${seed} round ${round}`;
        const topo = g.topoOrder();
        const rtopo = ref.topoOrder();
        expect(topo.order, ctx).toEqual(rtopo.order);
        expect([...topo.cyclic].sort(compareKeys), ctx).toEqual([...rtopo.cyclic].sort(compareKeys));
        for (const k of g.formulaKeys()) expect(g.formulaPrecedents(k).sort(compareKeys), ctx).toEqual(ref.formulaPrecedents(k).sort(compareKeys));
        for (const [s, r, c] of all) {
          const k = cellKey(s, r, c);
          expect([...g.directDependents(s, r, c)].sort(compareKeys), `${ctx} ${k}`).toEqual([...ref.directDependents(k)].sort(compareKeys));
          for (const depth of [1, 2, Infinity]) expect(sorted(g.dependents([k], depth)), `${ctx} ${k} depth ${depth}`).toEqual(sorted(ref.dependents([k], depth)));
        }
        const starts = all.filter(() => rand() < 0.1).map(([s, r, c]) => cellKey(s, r, c));
        expect(sorted(g.dependents(starts)), ctx).toEqual(sorted(ref.dependents(starts)));
        // edit: change, add and clear some formulas, then compare again
        for (let i = 0; i < 6; i++) {
          const [s, r, c] = all[Math.floor(rand() * all.length)]!;
          g.setFormula(s, r, c, rand() < 0.3 ? null : randomFormula(rand));
        }
      }
    }
  });

  it('Coverage reports each row of overlapping ranges exactly once', () => {
    const rand = rng(99);
    for (let t = 0; t < 200; t++) {
      const cov = new Coverage();
      const seen = new Set<number>();
      for (let i = 0; i < 15; i++) {
        const a = 1 + Math.floor(rand() * 40), b = 1 + Math.floor(rand() * 40);
        const r1 = Math.min(a, b), r2 = Math.max(a, b);
        const got: number[] = [];
        cov.takeGaps(1, r1, r2, (g1, g2) => { for (let r = g1; r <= g2; r++) got.push(r); });
        const want: number[] = [];
        for (let r = r1; r <= r2; r++) if (!seen.has(r)) { want.push(r); seen.add(r); }
        expect(got).toEqual(want);
      }
    }
  });

  it('workbook precedents, dependents and parity root causes match the brute-force model', async () => {
    const core = createCalcCore();
    const dir = tempDir();
    for (let seed = 1; seed <= 12; seed++) {
      const rand = rng(seed * 104729);
      const sheets = SHEETS.map((name) => {
        const cells: SynthCell[] = [];
        for (let r = 1; r <= ROWS; r++) for (let c = 1; c <= COLS; c++) {
          const x = rand();
          const ref = formatCell(r, c);
          // NOW()/OFFSET make most of the sheet volatile, so keep them out here
          if (x < 0.45) cells.push({ ref, f: randomFormula(rand).replace(/OFFSET\(([A-Z]+\d+),1,0\)|NOW\(\)/g, '$1').replace(/\+$/, '') || 'A1', v: Math.round(rand() * 20) });
          else if (x < 0.85) cells.push({ ref, v: Math.round(rand() * 20) });
        }
        return { name, cells };
      });
      const file = join(dir, `random-${seed}.xlsx`);
      writeFileSync(file, buildXlsx({ sheets }));
      const wb = await core.loadWorkbook(file);
      const impl = wb as unknown as { graph: DepGraph; populated: Map<number, Set<string>> };
      const g = impl.graph;
      const ref = new Reference(g);
      const populated = (k: string) => { const [s, r, c] = parseKey(k); return impl.populated.get(s)?.has(`${r}:${c}`) ?? false; };
      const addr = (k: string) => { const [s, r, c] = parseKey(k); return `${SHEETS[s]}!${formatCell(r, c)}`; };
      // brute-force precedents: expand every area to populated grid cells
      const refPrecedents = (start: string, depth: number) => {
        const seen = new Set<string>();
        let frontier = [start];
        for (let level = 0; frontier.length && level < depth; level++) {
          const next: string[] = [];
          for (const k of frontier) {
            const info = g.info(k);
            if (!info) continue;
            for (const a of info.areas) for (let r = a.r1; r <= Math.min(a.r2, ROWS); r++) for (let c = a.c1; c <= Math.min(a.c2, COLS); c++) {
              const p = cellKey(a.sheet, r, c);
              if (!populated(p) || seen.has(p) || p === start) continue;
              seen.add(p);
              if (g.has(p)) next.push(p);
            }
          }
          frontier = next;
        }
        return [...seen].sort(compareKeys).map(addr);
      };
      for (let s = 0; s < SHEETS.length; s++) for (let r = 1; r <= ROWS; r++) for (let c = 1; c <= COLS; c++) {
        const k = cellKey(s, r, c);
        const name = SHEETS[s]!, a1 = formatCell(r, c);
        for (const depth of [1, 2, Infinity]) {
          expect(wb.precedents(name, a1, depth).map((x) => `${x.sheet}!${x.ref}`), `seed ${seed} ${name}!${a1} depth ${depth}`).toEqual(refPrecedents(k, depth));
          const want = [...ref.dependents([k], depth).keys()].filter((x) => x !== k).sort(compareKeys).map(addr);
          expect(wb.dependents(name, a1, depth).map((x) => `${x.sheet}!${x.ref}`), `seed ${seed} ${name}!${a1} depth ${depth}`).toEqual(want);
        }
      }
      // root causes: the previous algorithm over materialised precedents
      const rep = wb.parityReport();
      const status = new Map(rep.issues.map((i) => [`${SHEETS.indexOf(i.sheet)}:${i.ref}`, i.status]));
      const st = (k: string) => { const [s, r, c] = parseKey(k); return status.get(`${s}:${formatCell(r, c)}`) ?? 'match'; };
      const bad = (k: string) => ['mismatch', 'unsupported-fn', 'external-link'].includes(st(k));
      const { order } = ref.topoOrder();
      const topoIndex = new Map(order.map((k, i) => [k, i]));
      const rootOf = new Map<string, string>();
      const earliest = (a: string, b: string) => (topoIndex.get(a)! <= topoIndex.get(b)! ? a : b);
      for (const k of order) {
        if (!bad(k)) continue;
        let root: string | undefined;
        for (const p of ref.formulaPrecedents(k)) {
          if (p === k || !bad(p)) continue;
          const pr = rootOf.get(p) ?? p;
          root = root === undefined ? pr : earliest(root, pr);
        }
        rootOf.set(k, root ?? k);
      }
      const finalRoot = (k: string): string => {
        let x = k;
        const seen = new Set([x]);
        for (;;) {
          const nx = rootOf.get(x) ?? x;
          if (nx === x || seen.has(nx)) return nx === x ? x : earliest(x, nx);
          seen.add(nx);
          x = nx;
        }
      };
      let mismatches = 0;
      for (const i of rep.issues) {
        if (i.status !== 'mismatch') continue;
        mismatches++;
        const k = order.find((x) => addr(x) === `${i.sheet}!${i.ref}`)!;
        const root = finalRoot(k);
        expect(i.rootCause ? `${i.rootCause.sheet}!${i.rootCause.ref}` : addr(k), `seed ${seed} ${i.sheet}!${i.ref}`).toBe(addr(root));
      }
      expect(mismatches, `seed ${seed}`).toBeGreaterThan(0);
      wb.close();
    }
  });
});
