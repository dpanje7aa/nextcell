/** A1 reference helpers. Rows and columns are 1-based. */
export const MAX_ROW = 1048576;
export const MAX_COL = 16384;

export function colToNum(col: string): number {
  let n = 0;
  for (let i = 0; i < col.length; i++) n = n * 26 + (col.toUpperCase().charCodeAt(i) - 64);
  return n;
}

export function numToCol(n: number): string {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export interface RC { row: number; col: number }
export interface Area { r1: number; c1: number; r2: number; c2: number }

const CELL_RE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/;

export function parseCell(ref: string): RC {
  const m = CELL_RE.exec(ref.trim());
  if (!m) throw new Error(`Invalid cell reference "${ref}"`);
  const col = colToNum(m[1]!);
  const row = Number(m[2]);
  if (row < 1 || row > MAX_ROW || col < 1 || col > MAX_COL) throw new Error(`Cell reference out of range "${ref}"`);
  return { row, col };
}

export function isCellRef(ref: string): boolean {
  const m = CELL_RE.exec(ref);
  if (!m) return false;
  const col = colToNum(m[1]!);
  const row = Number(m[2]);
  return row >= 1 && row <= MAX_ROW && col >= 1 && col <= MAX_COL;
}

export function formatCell(row: number, col: number): string {
  return numToCol(col) + row;
}

/** Parses "A1", "A1:D20", "A:C" or "3:5" into a normalised area. */
export function parseArea(range: string): Area {
  const parts = range.trim().split(':');
  if (parts.length === 1) {
    const c = parseCell(parts[0]!);
    return { r1: c.row, c1: c.col, r2: c.row, c2: c.col };
  }
  if (parts.length !== 2) throw new Error(`Invalid range "${range}"`);
  const [a, b] = parts as [string, string];
  const colOnly = /^\$?[A-Za-z]{1,3}$/;
  const rowOnly = /^\$?\d+$/;
  if (colOnly.test(a) && colOnly.test(b)) {
    const c1 = colToNum(a.replace('$', '')), c2 = colToNum(b.replace('$', ''));
    return { r1: 1, c1: Math.min(c1, c2), r2: MAX_ROW, c2: Math.max(c1, c2) };
  }
  if (rowOnly.test(a) && rowOnly.test(b)) {
    const r1 = Number(a.replace('$', '')), r2 = Number(b.replace('$', ''));
    return { r1: Math.min(r1, r2), c1: 1, r2: Math.max(r1, r2), c2: MAX_COL };
  }
  const p = parseCell(a), q = parseCell(b);
  return { r1: Math.min(p.row, q.row), c1: Math.min(p.col, q.col), r2: Math.max(p.row, q.row), c2: Math.max(p.col, q.col) };
}

export function formatArea(a: Area): string {
  if (a.r1 === a.r2 && a.c1 === a.c2) return formatCell(a.r1, a.c1);
  return `${formatCell(a.r1, a.c1)}:${formatCell(a.r2, a.c2)}`;
}

export const cellKey = (sheet: number, row: number, col: number): string => `${sheet}:${row}:${col}`;
export function parseKey(key: string): [number, number, number] {
  // Called for every formula cell on every pass: digits are read in place (no split, no substrings).
  let s = 0, r = 0, c = 0, i = 0;
  const n = key.length;
  let ch: number;
  for (; i < n && (ch = key.charCodeAt(i)) !== 58; i++) s = s * 10 + (ch - 48);
  for (i++; i < n && (ch = key.charCodeAt(i)) !== 58; i++) r = r * 10 + (ch - 48);
  for (i++; i < n; i++) c = c * 10 + (key.charCodeAt(i) - 48);
  return [s, r, c];
}

/** Quote a sheet name for use in a formula when needed. */
export function quoteSheet(name: string): string {
  if (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !isCellRef(name) && !/^(TRUE|FALSE)$/i.test(name) && !/^R\d*C\d*$/i.test(name)) return name;
  return `'${name.replace(/'/g, "''")}'`;
}
