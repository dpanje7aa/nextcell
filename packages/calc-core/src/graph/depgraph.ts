/**
 * Cell dependency graph built from our own formula analysis (the engine exposes
 * no precedents/dependents API). Keys are "sheet:row:col" with 0-based sheet
 * index and 1-based row/col.
 *
 * References are stored as written: a single-cell reference is one hash entry and
 * a range (A1:B9, A:A, 3:3) is one rectangle in a per-sheet 2-D stabbing index.
 * Nothing is ever expanded to the cells a range covers, so a sheet of running
 * totals (=SUM(A$1:An)) or whole-column lookups costs O(formulas + references),
 * not O(cells covered). Graph walks (dependents, topological order) work on runs
 * of formula cells (see FormulaIndex) instead of explicit cell-to-cell edges.
 */
import { analyzeFormula, type AnalysisContext, type FormulaInfo, type PrecedentArea } from '../formula/analyze.js';
import { cellKey, parseKey } from '../refs.js';
import { lowerBound, RectIndex, SegTree, upperBound, type RangeEntry } from './ranges.js';

/**
 * Formula cells sorted column-major per sheet, so the formula cells inside any area
 * form at most one contiguous run of positions per column of the area.
 */
export class FormulaIndex {
  readonly keys: string[];
  private readonly rows: Int32Array;
  private readonly posMap = new Map<string, number>();
  /** sheet -> sorted formula columns and their start offsets (starts has one extra end entry) */
  private readonly sheets = new Map<number, { cols: number[]; starts: number[] }>();

  constructor(keys: Iterable<string>) {
    const cells = [...keys].map((k) => { const [s, r, c] = parseKey(k); return { s, r, c, k }; });
    cells.sort((a, b) => a.s - b.s || a.c - b.c || a.r - b.r);
    this.keys = cells.map((x) => x.k);
    this.rows = Int32Array.from(cells, (x) => x.r);
    let sh: { cols: number[]; starts: number[] } | undefined;
    cells.forEach((x, i) => {
      this.posMap.set(x.k, i);
      if (!sh || x.s !== cells[i - 1]!.s) {
        sh?.starts.push(i);
        this.sheets.set(x.s, (sh = { cols: [], starts: [] }));
      }
      if (sh.cols[sh.cols.length - 1] !== x.c) { sh.cols.push(x.c); sh.starts.push(i); }
    });
    sh?.starts.push(cells.length);
  }

  get size(): number { return this.keys.length; }
  pos(key: string): number | undefined { return this.posMap.get(key); }

  /** Calls fn(lo, hi) for each run of positions [lo, hi) of formula cells inside the area. */
  forEachRun(a: PrecedentArea, fn: (lo: number, hi: number) => void): void {
    const sh = this.sheets.get(a.sheet);
    if (!sh) return;
    for (let i = lowerBound(sh.cols, a.c1); i < sh.cols.length && sh.cols[i]! <= a.c2; i++) {
      const lo = lowerBound(this.rows, a.r1, sh.starts[i]!, sh.starts[i + 1]!);
      const hi = upperBound(this.rows, a.r2, lo, sh.starts[i + 1]!);
      if (lo < hi) fn(lo, hi);
    }
  }
}

interface SheetRanges {
  /** dep -> rectangles (multi-cell references) it reads on this sheet */
  byDep: Map<string, RangeEntry[]>;
  index: RectIndex | null;
}

export class DepGraph {
  private infos = new Map<string, FormulaInfo>();
  /** single-cell references: cell key -> formula cells reading it */
  /** One dependent is stored as the key itself; a Set only once there are several. */
  private cellRefs = new Map<string, Set<string> | string>();
  /** multi-cell references, per sheet */
  private rangeRefs = new Map<number, SheetRanges>();
  /** Formula cells whose precedents cannot be determined statically. */
  readonly dynamicCells = new Set<string>();
  readonly volatileCells = new Set<string>();
  private fIndex: FormulaIndex | null = null;
  private epoch = 0;

  constructor(private ctx: AnalysisContext) {}

  get context(): AnalysisContext { return this.ctx; }

  formulaKeys(): IterableIterator<string> { return this.infos.keys(); }
  has(key: string): boolean { return this.infos.has(key); }
  info(key: string): FormulaInfo | undefined { return this.infos.get(key); }

  /** Set (or clear with null) the formula of a cell. */
  setFormula(sheet: number, row: number, col: number, formula: string | null, preAnalyzed?: FormulaInfo): void {
    const key = cellKey(sheet, row, col);
    if (this.infos.has(key)) this.removeEdges(key);
    if (formula === null) {
      if (this.infos.delete(key)) this.fIndex = null;
      this.dynamicCells.delete(key);
      this.volatileCells.delete(key);
      return;
    }
    const info = preAnalyzed ?? analyzeFormula(formula, sheet, this.ctx, row);
    if (!this.infos.has(key)) this.fIndex = null;
    this.infos.set(key, info);
    if (info.dynamic) this.dynamicCells.add(key); else this.dynamicCells.delete(key);
    if (info.volatile) this.volatileCells.add(key); else this.volatileCells.delete(key);
    for (const a of info.areas) this.addEdge(a, key);
  }

  private addEdge(a: PrecedentArea, dep: string) {
    if (a.r1 === a.r2 && a.c1 === a.c2) {
      const k = cellKey(a.sheet, a.r1, a.c1);
      const cur = this.cellRefs.get(k);
      if (cur === undefined) this.cellRefs.set(k, dep);
      else if (typeof cur === 'string') { if (cur !== dep) this.cellRefs.set(k, new Set([cur, dep])); }
      else cur.add(dep);
      return;
    }
    let sr = this.rangeRefs.get(a.sheet);
    if (!sr) this.rangeRefs.set(a.sheet, (sr = { byDep: new Map(), index: null }));
    let l = sr.byDep.get(dep);
    if (!l) sr.byDep.set(dep, (l = []));
    l.push({ r1: a.r1, r2: a.r2, c1: a.c1, c2: a.c2, dep });
    sr.index = null;
  }

  private removeEdges(dep: string) {
    const info = this.infos.get(dep);
    if (!info) return;
    for (const a of info.areas) {
      if (a.r1 === a.r2 && a.c1 === a.c2) {
        const k = cellKey(a.sheet, a.r1, a.c1);
        const set = this.cellRefs.get(k);
        if (typeof set === 'string') { if (set === dep) this.cellRefs.delete(k); }
        else if (set) { set.delete(dep); if (!set.size) this.cellRefs.delete(k); }
        continue;
      }
      const sr = this.rangeRefs.get(a.sheet);
      if (sr && sr.byDep.delete(dep)) sr.index = null;
    }
  }

  private rectIndex(sheet: number): RectIndex | null {
    const sr = this.rangeRefs.get(sheet);
    if (!sr || !sr.byDep.size) return null;
    if (!sr.index) {
      const entries: RangeEntry[] = [];
      for (const l of sr.byDep.values()) entries.push(...l);
      sr.index = new RectIndex(entries);
    }
    return sr.index;
  }

  /** Visit formula cells that read (sheet,row,col) directly. With an epoch, range nodes already reported in that walk are skipped. */
  private forEachStaticDependent(sheet: number, row: number, col: number, visit: (dep: string) => void, epoch = 0) {
    const set = this.cellRefs.get(cellKey(sheet, row, col));
    if (typeof set === 'string') visit(set);
    else if (set) for (const d of set) visit(d);
    this.rectIndex(sheet)?.query(row, col, visit, epoch);
  }

  /** Formula cells that read (sheet,row,col) directly — statically known edges only. */
  staticDependents(sheet: number, row: number, col: number): Set<string> {
    const out = new Set<string>();
    this.forEachStaticDependent(sheet, row, col, (d) => out.add(d));
    return out;
  }

  /** Direct dependents, conservatively including every dynamic (OFFSET/INDIRECT) cell. */
  directDependents(sheet: number, row: number, col: number): Set<string> {
    const out = this.staticDependents(sheet, row, col);
    const self = cellKey(sheet, row, col);
    for (const d of this.dynamicCells) if (d !== self) out.add(d);
    return out;
  }

  /** Transitive dependents (excluding the start cells unless reachable through a cycle). */
  dependents(starts: string[], depth = Infinity): Map<string, number> {
    const dist = new Map<string, number>();
    const epoch = ++this.epoch;
    let frontier = starts;
    let level = 0;
    let dynamicPending = this.dynamicCells.size > 0;
    while (frontier.length && level < depth) {
      level++;
      const next: string[] = [];
      const lv = level;
      const add = (d: string) => {
        if (dist.has(d)) return;
        dist.set(d, lv);
        next.push(d);
      };
      for (const k of frontier) {
        const [s, r, c] = parseKey(k);
        this.forEachStaticDependent(s, r, c, add, epoch);
      }
      // every dynamic cell is a direct dependent of every cell other than itself
      if (dynamicPending) {
        dynamicPending = false;
        for (const d of this.dynamicCells) {
          if (dist.has(d)) continue;
          if (frontier.some((k) => k !== d)) add(d); else dynamicPending = true;
        }
      }
      frontier = next;
    }
    return dist;
  }

  /** Column-major index of the current formula cells (rebuilt after cells gain or lose a formula). */
  formulaIndex(): FormulaIndex {
    if (!this.fIndex) this.fIndex = new FormulaIndex(this.infos.keys());
    return this.fIndex;
  }

  /** Formula cells located inside an area. */
  formulaCellsIn(a: PrecedentArea): string[] {
    const fi = this.formulaIndex();
    const out: string[] = [];
    fi.forEachRun(a, (lo, hi) => { for (let i = lo; i < hi; i++) out.push(fi.keys[i]!); });
    return out;
  }

  /** Formula cells this formula cell reads directly. Inherently as large as the ranges it reads. */
  formulaPrecedents(key: string): string[] {
    const info = this.infos.get(key);
    if (!info) return [];
    const out = new Set<string>();
    for (const a of info.areas) for (const k of this.formulaCellsIn(a)) out.add(k);
    return [...out];
  }

  /**
   * Topological order of formula cells (precedents first). Cells in cycles, or
   * downstream of one, are appended in key order; `cyclic` holds the cycle members.
   *
   * The order is exactly that of Kahn's algorithm with a FIFO queue seeded in formula
   * insertion order (the previous, edge-materialising implementation): it is sorted by
   * longest-path level, and within a level by (queue position of the last precedent,
   * insertion order). It is computed on runs of formula cells with segment trees:
   * Tarjan's SCC algorithm with "next unvisited cell" skip pointers and an on-stack
   * range-minimum, then range-maximum queries for levels and queue positions.
   * Cost O((formulas + references x formula columns spanned) x log n).
   */
  topoOrder(): { order: string[]; cyclic: Set<string> } {
    const fi = this.formulaIndex();
    const n = fi.size;
    const keyIdx = new Int32Array(n);
    {
      let i = 0;
      for (const k of this.infos.keys()) keyIdx[fi.pos(k)!] = i++;
    }
    // runs of formula-cell positions read by each formula cell (CSR layout)
    const runStart = new Int32Array(n + 1);
    const runsTmp: number[] = [];
    for (let p = 0; p < n; p++) {
      runStart[p] = runsTmp.length / 2;
      for (const a of this.infos.get(fi.keys[p]!)!.areas) fi.forEachRun(a, (lo, hi) => { runsTmp.push(lo, hi); });
    }
    runStart[n] = runsTmp.length / 2;
    const runs = Int32Array.from(runsTmp);
    runsTmp.length = 0;
    const selfLoop = (p: number) => {
      for (let ri = runStart[p]!; ri < runStart[p + 1]!; ri++) if (runs[2 * ri]! <= p && p < runs[2 * ri + 1]!) return true;
      return false;
    };

    // --- Tarjan SCC over range edges (iterative)
    const index = new Int32Array(n).fill(-1);
    const low = new Int32Array(n);
    const onStack = new SegTree(n, false);
    const skip = new Int32Array(n + 1);
    for (let i = 0; i <= n; i++) skip[i] = i;
    const find = (x: number) => {
      let r = x;
      while (skip[r] !== r) r = skip[r]!;
      while (skip[x] !== r) { const t = skip[x]!; skip[x] = r; x = t; }
      return r;
    };
    const stack = new Int32Array(n);
    let sp = 0;
    const fV = new Int32Array(n), fR = new Int32Array(n), fC = new Int32Array(n);
    let fsp = 0;
    let counter = 0;
    const emitted = new Int32Array(n);
    let ne = 0;
    const cyclicFlag = new Uint8Array(n);
    const push = (w: number) => {
      index[w] = low[w] = counter++;
      stack[sp++] = w;
      onStack.set(w, index[w]!);
      skip[w] = w + 1;
      fV[fsp] = w; fR[fsp] = runStart[w]!; fC[fsp] = 0; fsp++;
    };
    for (let root = 0; root < n; root++) {
      if (index[root]! >= 0) continue;
      push(root);
      while (fsp > 0) {
        const f = fsp - 1;
        const v = fV[f]!;
        let ri = fR[f]!, cur = fC[f]!;
        const rEnd = runStart[v + 1]!;
        let descended = false;
        while (ri < rEnd) {
          const lo = runs[2 * ri]!, hi = runs[2 * ri + 1]!;
          const w = find(cur > lo ? cur : lo);
          if (w < hi) {
            fR[f] = ri; fC[f] = w + 1;
            push(w);
            descended = true;
            break;
          }
          const m = onStack.query(lo, hi);
          if (m < low[v]!) low[v] = m;
          ri++;
          cur = 0;
        }
        if (descended) continue;
        fsp--;
        if (fsp > 0) { const u = fV[fsp - 1]!; if (low[v]! < low[u]!) low[u] = low[v]!; }
        if (low[v] === index[v]) {
          const first = ne;
          let w: number;
          do {
            w = stack[--sp]!;
            onStack.set(w, Infinity);
            emitted[ne++] = w;
          } while (w !== v);
          if (ne - first > 1 || selfLoop(v)) for (let i = first; i < ne; i++) cyclicFlag[emitted[i]!] = 1;
        }
      }
    }

    // --- longest-path levels (Infinity for cycle members and everything downstream)
    const levelTree = new SegTree(n, true);
    const level = new Float64Array(n);
    for (let i = 0; i < n; i++) {
      const p = emitted[i]!;
      let lv: number;
      if (cyclicFlag[p]) lv = Infinity;
      else {
        let m = -1;
        for (let ri = runStart[p]!; ri < runStart[p + 1]!; ri++) {
          const q = levelTree.query(runs[2 * ri]!, runs[2 * ri + 1]!);
          if (q > m) m = q;
        }
        lv = m + 1;
      }
      level[p] = lv;
      levelTree.set(p, lv);
    }

    // --- Kahn FIFO positions, level by level
    const byLevel: number[][] = [];
    const rest: string[] = [];
    for (let p = 0; p < n; p++) {
      const lv = level[p]!;
      if (lv === Infinity) { rest.push(fi.keys[p]!); continue; }
      (byLevel[lv] ??= []).push(p);
    }
    const posTree = new SegTree(n, true);
    const lastPred = new Float64Array(n);
    const order: string[] = [];
    for (const bucket of byLevel) {
      if (!bucket) continue;
      for (const p of bucket) {
        let m = -1;
        for (let ri = runStart[p]!; ri < runStart[p + 1]!; ri++) {
          const q = posTree.query(runs[2 * ri]!, runs[2 * ri + 1]!);
          if (q > m) m = q;
        }
        lastPred[p] = m;
      }
      bucket.sort((a, b) => lastPred[a]! - lastPred[b]! || keyIdx[a]! - keyIdx[b]!);
      for (const p of bucket) {
        posTree.set(p, order.length);
        order.push(fi.keys[p]!);
      }
    }
    const cyclic = new Set<string>();
    for (let p = 0; p < n; p++) if (cyclicFlag[p]) cyclic.add(fi.keys[p]!);
    rest.sort(compareKeys);
    order.push(...rest);
    return { order, cyclic };
  }
}

export function compareKeys(a: string, b: string): number {
  const [s1, r1, c1] = parseKey(a);
  const [s2, r2, c2] = parseKey(b);
  return s1 - s2 || r1 - r2 || c1 - c2;
}

/** Tarjan SCC (iterative). Returns every strongly connected component. */
export function stronglyConnected(nodes: Iterable<string>, edges: (k: string) => string[]): string[][] {
  const index = new Map<string, number>();
  const low = new Map<string, number>();
  const onStack = new Set<string>();
  const stack: string[] = [];
  const comps: string[][] = [];
  let idx = 0;
  for (const root of nodes) {
    if (index.has(root)) continue;
    const work: Array<{ v: string; it: number; e: string[] }> = [{ v: root, it: 0, e: edges(root) }];
    index.set(root, idx); low.set(root, idx); idx++;
    stack.push(root); onStack.add(root);
    while (work.length) {
      const top = work[work.length - 1]!;
      if (top.it < top.e.length) {
        const w = top.e[top.it++]!;
        if (!index.has(w)) {
          index.set(w, idx); low.set(w, idx); idx++;
          stack.push(w); onStack.add(w);
          work.push({ v: w, it: 0, e: edges(w) });
        } else if (onStack.has(w)) {
          low.set(top.v, Math.min(low.get(top.v)!, index.get(w)!));
        }
      } else {
        work.pop();
        if (work.length) {
          const parent = work[work.length - 1]!;
          low.set(parent.v, Math.min(low.get(parent.v)!, low.get(top.v)!));
        }
        if (low.get(top.v) === index.get(top.v)) {
          const comp: string[] = [];
          let w: string;
          do {
            w = stack.pop()!;
            onStack.delete(w);
            comp.push(w);
          } while (w !== top.v);
          comps.push(comp);
        }
      }
    }
  }
  return comps;
}

/** Nodes that belong to a cycle (SCC of size > 1, or a self-loop). */
export function sccCycleMembers(nodes: Iterable<string>, edges: (k: string) => string[]): Set<string> {
  const out = new Set<string>();
  for (const comp of stronglyConnected(nodes, edges)) {
    if (comp.length > 1 || edges(comp[0]!).includes(comp[0]!)) for (const c of comp) out.add(c);
  }
  return out;
}

/**
 * Greedy feedback vertex set: cells whose removal makes the graph acyclic.
 * Picks, per cyclic component, the cell with the largest in*out degree inside it.
 */
export function feedbackCells(nodes: Iterable<string>, edges: (k: string) => string[]): string[] {
  const cuts = new Set<string>();
  let remaining = new Set(nodes);
  for (let guard = 0; guard < 100000; guard++) {
    const e = (k: string) => edges(k).filter((p) => remaining.has(p));
    const comps = stronglyConnected(remaining, e).filter((c) => c.length > 1 || e(c[0]!).includes(c[0]!));
    if (!comps.length) break;
    for (const comp of comps) {
      const inComp = new Set(comp);
      const indeg = new Map<string, number>();
      const outdeg = new Map<string, number>();
      for (const v of comp) {
        const ps = e(v).filter((p) => inComp.has(p));
        indeg.set(v, ps.length);
        for (const p of ps) outdeg.set(p, (outdeg.get(p) ?? 0) + 1);
      }
      let best = comp[0]!, bestScore = -1;
      for (const v of [...comp].sort(compareKeys)) {
        const sc = (indeg.get(v) ?? 0) * (outdeg.get(v) ?? 0);
        if (sc > bestScore) { best = v; bestScore = sc; }
      }
      cuts.add(best);
    }
    remaining = new Set([...remaining].filter((k) => !cuts.has(k)));
  }
  return [...cuts].sort(compareKeys);
}
