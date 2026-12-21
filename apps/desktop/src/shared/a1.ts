/** A1-reference helpers shared by main and renderer. Rows/cols are 0-based. */

export interface CellPos {
  row: number;
  col: number;
}
export interface RangePos {
  start: CellPos;
  end: CellPos;
}
export interface QualifiedRange {
  sheet?: string;
  range: RangePos;
  /** Original range text without sheet, e.g. "A1:B4" */
  text: string;
}

export function colToIndex(col: string): number {
  let n = 0;
  for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export function indexToCol(index: number): string {
  let s = '';
  let n = index + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

const CELL_RE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/;

export function parseCell(ref: string): CellPos | null {
  const m = CELL_RE.exec(ref.trim());
  if (!m) return null;
  return { col: colToIndex(m[1]), row: parseInt(m[2], 10) - 1 };
}

export function cellToRef(pos: CellPos): string {
  return `${indexToCol(pos.col)}${pos.row + 1}`;
}

export function parseRange(text: string): RangePos | null {
  const parts = text.trim().split(':');
  if (parts.length === 1) {
    const c = parseCell(parts[0]);
    return c ? { start: c, end: c } : null;
  }
  if (parts.length !== 2) return null;
  const a = parseCell(parts[0]);
  const b = parseCell(parts[1]);
  if (!a || !b) return null;
  return {
    start: { row: Math.min(a.row, b.row), col: Math.min(a.col, b.col) },
    end: { row: Math.max(a.row, b.row), col: Math.max(a.col, b.col) },
  };
}

export function rangeToText(r: RangePos): string {
  const a = cellToRef(r.start);
  const b = cellToRef(r.end);
  return a === b ? a : `${a}:${b}`;
}

export function splitSheet(ref: string): { sheet?: string; rest: string } {
  const s = ref.trim();
  const bang = s.lastIndexOf('!');
  if (bang < 0) return { rest: s };
  let sheet = s.slice(0, bang);
  if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
  return { sheet, rest: s.slice(bang + 1) };
}

/** Parse "Sheet!A1:B2", "'My Sheet'!A1", or "A1:B2". */
export function parseQualified(ref: string): QualifiedRange | null {
  const { sheet, rest } = splitSheet(ref);
  const range = parseRange(rest);
  if (!range) return null;
  return { sheet, range, text: rangeToText(range) };
}

export function quoteSheet(sheet: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
}

export function qualify(sheet: string, ref: string): string {
  return `${quoteSheet(sheet)}!${ref}`;
}

export function inRange(pos: CellPos, r: RangePos): boolean {
  return pos.row >= r.start.row && pos.row <= r.end.row && pos.col >= r.start.col && pos.col <= r.end.col;
}

export function rangeSize(r: RangePos): { rows: number; cols: number } {
  return { rows: r.end.row - r.start.row + 1, cols: r.end.col - r.start.col + 1 };
}

export function* eachCell(r: RangePos): Generator<CellPos> {
  for (let row = r.start.row; row <= r.end.row; row++)
    for (let col = r.start.col; col <= r.end.col; col++) yield { row, col };
}

export function addrKey(sheet: string, ref: string): string {
  return `${sheet}!${ref.replace(/\$/g, '').toUpperCase()}`;
}
