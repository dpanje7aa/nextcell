/**
 * Index structures that let the dependency graph keep range references as ranges
 * (never expanded to the cells they cover), so memory and time scale with the
 * number of formulas and references rather than with the cells a range spans.
 */
import type { Area } from '../refs.js';

/** First index in [lo, hi) with a[i] >= x. */
export function lowerBound(a: ArrayLike<number>, x: number, lo = 0, hi = a.length): number {
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (a[mid]! < x) lo = mid + 1; else hi = mid;
  }
  return lo;
}

/** First index in [lo, hi) with a[i] > x. */
export function upperBound(a: ArrayLike<number>, x: number, lo = 0, hi = a.length): number {
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (a[mid]! <= x) lo = mid + 1; else hi = mid;
  }
  return lo;
}

/** Point-update / range-aggregate segment tree (min or max) over positions 0..n-1. */
export class SegTree {
  private readonly size: number;
  private readonly t: Float64Array;
  readonly identity: number;

  constructor(n: number, private readonly isMax: boolean) {
    let size = 1;
    while (size < Math.max(1, n)) size <<= 1;
    this.size = size;
    this.identity = isMax ? -Infinity : Infinity;
    this.t = new Float64Array(2 * size).fill(this.identity);
  }

  set(i: number, v: number): void {
    const t = this.t;
    let p = i + this.size;
    t[p] = v;
    for (p >>= 1; p >= 1; p >>= 1) {
      const a = t[2 * p]!, b = t[2 * p + 1]!;
      t[p] = this.isMax ? (a > b ? a : b) : (a < b ? a : b);
    }
  }

  /** Aggregate over positions [lo, hi). */
  query(lo: number, hi: number): number {
    const t = this.t;
    let res = this.identity;
    let l = lo + this.size, r = hi + this.size;
    while (l < r) {
      if (l & 1) { const v = t[l++]!; if (this.isMax ? v > res : v < res) res = v; }
      if (r & 1) { const v = t[--r]!; if (this.isMax ? v > res : v < res) res = v; }
      l >>= 1;
      r >>= 1;
    }
    return res;
  }
}

/**
 * Static stabbing index over closed integer intervals [lo, hi] (a segment tree over
 * the elementary intervals between endpoints). Each interval is stored in O(log n)
 * nodes; a point query walks one leaf-to-root path and reports every node's list.
 */
export class Stab1D {
  private readonly bounds: number[];
  private readonly size: number;
  readonly lists: Array<number[] | undefined>;

  constructor(items: ReadonlyArray<{ lo: number; hi: number; id: number }>) {
    const pts = new Set<number>();
    for (const it of items) { pts.add(it.lo); pts.add(it.hi + 1); }
    this.bounds = [...pts].sort((a, b) => a - b);
    const leaves = Math.max(1, this.bounds.length - 1);
    let size = 1;
    while (size < leaves) size <<= 1;
    this.size = size;
    this.lists = new Array(2 * size);
    for (const it of items) {
      let l = lowerBound(this.bounds, it.lo) + size;
      let r = lowerBound(this.bounds, it.hi + 1) + size;
      while (l < r) {
        if (l & 1) this.add(l++, it.id);
        if (r & 1) this.add(--r, it.id);
        l >>= 1;
        r >>= 1;
      }
    }
  }

  private add(node: number, id: number) {
    const l = this.lists[node];
    if (l) l.push(id); else this.lists[node] = [id];
  }

  get nodeCount(): number { return 2 * this.size; }

  /** Calls fn(node, ids) for every non-empty node whose intervals contain x. */
  stab(x: number, fn: (node: number, ids: number[]) => void): void {
    const i = upperBound(this.bounds, x) - 1;
    if (i < 0 || i >= this.bounds.length - 1) return;
    for (let node = i + this.size; node >= 1; node >>= 1) {
      const l = this.lists[node];
      if (l) fn(node, l);
    }
  }
}

export interface RangeEntry { r1: number; r2: number; c1: number; c2: number; dep: string }

/**
 * 2-D stabbing index of rectangles for one sheet: a column segment tree whose nodes
 * hold row segment trees. A query (row, col) reports every rectangle containing it.
 * With an epoch, a row-tree node already reported in the same traversal is skipped,
 * so a breadth-first walk reports each stored rectangle at most O(1) times per node.
 */
export class RectIndex {
  private readonly cols: Stab1D;
  private readonly rows = new Map<number, { tree: Stab1D; marks: Uint32Array }>();

  constructor(private readonly entries: RangeEntry[]) {
    this.cols = new Stab1D(entries.map((e, id) => ({ lo: e.c1, hi: e.c2, id })));
    this.cols.lists.forEach((ids, node) => {
      if (!ids) return;
      const tree = new Stab1D(ids.map((id) => ({ lo: entries[id]!.r1, hi: entries[id]!.r2, id })));
      this.rows.set(node, { tree, marks: new Uint32Array(tree.nodeCount) });
    });
  }

  query(row: number, col: number, visit: (dep: string) => void, epoch = 0): void {
    this.cols.stab(col, (cnode) => {
      const rt = this.rows.get(cnode)!;
      rt.tree.stab(row, (rnode, ids) => {
        if (epoch) {
          if (rt.marks[rnode] === epoch) return;
          rt.marks[rnode] = epoch;
        }
        for (const id of ids) visit(this.entries[id]!.dep);
      });
    });
  }
}

/** Sorted (column -> rows) index of a fixed set of cells on one sheet. */
export class ColumnIndex {
  private readonly cols: number[];
  private readonly rows = new Map<number, Int32Array>();

  constructor(cells: Iterable<[number, number]>) {
    const tmp = new Map<number, number[]>();
    for (const [r, c] of cells) {
      let l = tmp.get(c);
      if (!l) tmp.set(c, (l = []));
      l.push(r);
    }
    this.cols = [...tmp.keys()].sort((a, b) => a - b);
    for (const [c, l] of tmp) this.rows.set(c, Int32Array.from(l).sort());
  }

  /** Last row and column holding a cell (0 when empty). */
  extent(): { maxRow: number; maxCol: number } {
    let maxRow = 0;
    for (const rows of this.rows.values()) if (rows.length && rows[rows.length - 1]! > maxRow) maxRow = rows[rows.length - 1]!;
    return { maxRow, maxCol: this.cols.length ? this.cols[this.cols.length - 1]! : 0 };
  }

  /** Calls fn(col, rows, lo, hi) for each column of the area with cells rows[lo..hi) inside it. */
  forEachRun(a: Area, fn: (col: number, rows: Int32Array, lo: number, hi: number) => void): void {
    for (let i = lowerBound(this.cols, a.c1); i < this.cols.length && this.cols[i]! <= a.c2; i++) {
      const c = this.cols[i]!;
      const rows = this.rows.get(c)!;
      const lo = lowerBound(rows, a.r1);
      const hi = upperBound(rows, a.r2, lo);
      if (lo < hi) fn(c, rows, lo, hi);
    }
  }
}

/**
 * Remembers which row intervals of each column were already visited, so that
 * enumerating many overlapping ranges (running totals, whole columns) touches each
 * cell once. takeGaps reports the parts of [r1, r2] not seen before, then marks it.
 */
export class Coverage {
  private readonly cols = new Map<number, { s: number[]; e: number[] }>();

  takeGaps(col: number, r1: number, r2: number, gap: (g1: number, g2: number) => void): void {
    let iv = this.cols.get(col);
    if (!iv) this.cols.set(col, (iv = { s: [], e: [] }));
    const { s, e } = iv;
    // first interval that ends at or after r1 - 1 (touching intervals are merged)
    const i0 = lowerBound(e, r1 - 1);
    let cursor = r1;
    let i = i0;
    for (; i < s.length && s[i]! <= r2 + 1; i++) {
      if (s[i]! > cursor && cursor <= r2) gap(cursor, Math.min(s[i]! - 1, r2));
      cursor = Math.max(cursor, e[i]! + 1);
    }
    if (cursor <= r2) gap(cursor, r2);
    // merge [r1, r2] with intervals i0..i-1
    const ns = i > i0 ? Math.min(r1, s[i0]!) : r1;
    const ne = i > i0 ? Math.max(r2, e[i - 1]!) : r2;
    s.splice(i0, i - i0, ns);
    e.splice(i0, i - i0, ne);
  }
}
