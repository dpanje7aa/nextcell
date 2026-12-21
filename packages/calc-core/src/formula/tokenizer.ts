/**
 * Excel formula tokenizer (en-US file syntax, as stored in OOXML <f> elements,
 * i.e. without the leading "="). Every token keeps its source span so callers
 * can rewrite formulas textually (shared-formula translation, UDF rewriting).
 */
import { colToNum, MAX_COL, MAX_ROW } from '../refs.js';

export type TokenType =
  | 'num' | 'str' | 'bool' | 'err' | 'ref' | 'name' | 'func' | 'structref'
  | 'op' | 'lparen' | 'rparen' | 'comma' | 'semicolon' | 'lbrace' | 'rbrace' | 'ws';

export interface SheetPrefix {
  /** External workbook index ("1" in [1]Sheet1!A1) or a path, when present. */
  external?: string;
  sheet?: string;
  /** Last sheet of a 3D reference Sheet1:Sheet3!A1. */
  sheet2?: string;
}

export interface RefPart {
  /** 'cell' (A1), 'area' (A1:B2), 'cols' (A:C), 'rows' (3:5), 'refError' (#REF!). */
  kind: 'cell' | 'area' | 'cols' | 'rows' | 'refError';
  r1: number; c1: number; r2: number; c2: number;
  r1Abs: boolean; c1Abs: boolean; r2Abs: boolean; c2Abs: boolean;
}

export interface Token {
  type: TokenType;
  text: string;
  start: number;
  end: number;
  /** num value / bool value */
  value?: number | boolean | string;
  prefix?: SheetPrefix;
  ref?: RefPart;
  /** For func tokens: the normalised function name (upper case, without _xlfn. etc). */
  fname?: string;
  /** For func/name tokens: the raw name as written. */
  raw?: string;
  /** For structref: table name ('' for this-table) and inner spec. */
  table?: string;
  spec?: string;
}

const ERRORS = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#SPILL!', '#CALC!', '#FIELD!', '#BLOCKED!', '#UNKNOWN!', '#CONNECT!', '#BUSY!'];
const IDENT_START = /[A-Za-z_\\\u00C0-\uFFFF]/;
const IDENT_CHAR = /[A-Za-z0-9_.\\?\u00C0-\uFFFF]/;

export function normaliseFunctionName(raw: string): string {
  let n = raw.toUpperCase();
  for (;;) {
    const before = n;
    for (const p of ['_XLFN.', '_XLWS.', '_XLUDF.', '_XLETA.']) if (n.startsWith(p)) n = n.slice(p.length);
    if (n === before) break;
  }
  return n;
}

export class FormulaSyntaxError extends Error {}

/** Try to read a cell / area / column / row reference at position i. */
function readRefAt(s: string, i: number): { ref: RefPart; end: number } | null {
  const rest = s.slice(i);
  let m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}))?/.exec(rest);
  if (m) {
    const end = i + m[0].length;
    const next = s[end];
    if (next !== undefined && (IDENT_CHAR.test(next) || next === '(' || next === '[' || next === '!')) {
      // part of a longer identifier / function name
    } else {
      const c1 = colToNum(m[2]!), r1 = Number(m[4]);
      if (c1 <= MAX_COL && r1 >= 1 && r1 <= MAX_ROW) {
        if (m[5] !== undefined) {
          const c2 = colToNum(m[6]!), r2 = Number(m[8]);
          if (c2 <= MAX_COL && r2 >= 1 && r2 <= MAX_ROW) {
            return { ref: { kind: 'area', r1, c1, r2, c2, c1Abs: m[1] === '$', r1Abs: m[3] === '$', c2Abs: m[5] === '$', r2Abs: m[7] === '$' }, end };
          }
        } else {
          return { ref: { kind: 'cell', r1, c1, r2: r1, c2: c1, c1Abs: m[1] === '$', r1Abs: m[3] === '$', c2Abs: m[1] === '$', r2Abs: m[3] === '$' }, end };
        }
      }
    }
  }
  m = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_.(])/.exec(rest);
  if (m) {
    const c1 = colToNum(m[2]!), c2 = colToNum(m[4]!);
    if (c1 <= MAX_COL && c2 <= MAX_COL) {
      return { ref: { kind: 'cols', r1: 1, c1, r2: MAX_ROW, c2, c1Abs: m[1] === '$', c2Abs: m[3] === '$', r1Abs: true, r2Abs: true }, end: i + m[0].length };
    }
  }
  m = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![0-9A-Za-z_.(])/.exec(rest);
  if (m) {
    const r1 = Number(m[2]), r2 = Number(m[4]);
    if (r1 >= 1 && r2 >= 1 && r1 <= MAX_ROW && r2 <= MAX_ROW) {
      return { ref: { kind: 'rows', r1, c1: 1, r2, c2: MAX_COL, r1Abs: m[1] === '$', r2Abs: m[3] === '$', c1Abs: true, c2Abs: true }, end: i + m[0].length };
    }
  }
  if (rest.startsWith('#REF!')) {
    return { ref: { kind: 'refError', r1: 0, c1: 0, r2: 0, c2: 0, r1Abs: false, c1Abs: false, r2Abs: false, c2Abs: false }, end: i + 5 };
  }
  return null;
}

function parsePrefixText(text: string): SheetPrefix {
  const p: SheetPrefix = {};
  let t = text;
  const ext = /^(.*)\[([^\]]+)\](.*)$/.exec(t);
  if (ext) {
    p.external = ext[1] ? ext[1] + '[' + ext[2] + ']' : ext[2];
    t = ext[3]!;
  }
  if (t !== '') {
    const colon = t.indexOf(':');
    if (colon > 0) {
      p.sheet = t.slice(0, colon);
      p.sheet2 = t.slice(colon + 1);
    } else p.sheet = t;
  }
  return p;
}

/** Read a sheet prefix ("Sheet1!", "'My Sheet'!", "[1]Sheet1!", "Sheet1:Sheet3!") at i. */
function readPrefixAt(s: string, i: number): { prefix: SheetPrefix; end: number } | null {
  if (s[i] === "'") {
    let j = i + 1;
    let text = '';
    while (j < s.length) {
      if (s[j] === "'") {
        if (s[j + 1] === "'") { text += "'"; j += 2; continue; }
        break;
      }
      text += s[j];
      j++;
    }
    if (s[j] !== "'" || s[j + 1] !== '!') return null;
    return { prefix: parsePrefixText(text), end: j + 2 };
  }
  const m = /^((?:\[[^\]]+\])?[A-Za-z0-9_.\\\u00C0-\uFFFF]*(?::[A-Za-z0-9_.\\\u00C0-\uFFFF]+)?)!/.exec(s.slice(i));
  if (m && m[1] !== '') return { prefix: parsePrefixText(m[1]!), end: i + m[0].length };
  return null;
}

function readBracketed(s: string, i: number): number {
  // s[i] === '[' ; returns index after the matching ']' (handles nesting and ' escapes)
  let depth = 0;
  let j = i;
  while (j < s.length) {
    const ch = s[j];
    if (ch === "'") { j += 2; continue; }
    if (ch === '[') depth++;
    else if (ch === ']') {
      depth--;
      if (depth === 0) return j + 1;
    }
    j++;
  }
  throw new FormulaSyntaxError('Unbalanced [ in structured reference');
}

export function tokenize(formula: string): Token[] {
  const s = formula.startsWith('=') ? formula.slice(1) : formula;
  const offset = formula.length - s.length;
  const out: Token[] = [];
  let i = 0;
  const push = (t: Omit<Token, 'start' | 'end'>, start: number, end: number) => out.push({ ...t, start: start + offset, end: end + offset } as Token);
  const prevSignificant = () => {
    for (let k = out.length - 1; k >= 0; k--) if (out[k]!.type !== 'ws') return out[k]!;
    return undefined;
  };
  // Whether the next token is in operand position (so '-' is unary, '{' starts an array, etc.)
  const operandExpected = () => {
    const p = prevSignificant();
    if (!p) return true;
    return p.type === 'op' && p.text !== '%' && p.text !== '#' ? true : ['lparen', 'comma', 'semicolon', 'lbrace', 'func'].includes(p.type);
  };

  while (i < s.length) {
    const ch = s[i]!;
    const start = i;
    if (/\s/.test(ch)) {
      while (i < s.length && /\s/.test(s[i]!)) i++;
      push({ type: 'ws', text: s.slice(start, i) }, start, i);
      continue;
    }
    if (ch === '"') {
      let j = i + 1;
      let val = '';
      while (j < s.length) {
        if (s[j] === '"') {
          if (s[j + 1] === '"') { val += '"'; j += 2; continue; }
          break;
        }
        val += s[j];
        j++;
      }
      if (j >= s.length) throw new FormulaSyntaxError('Unterminated string');
      i = j + 1;
      push({ type: 'str', text: s.slice(start, i), value: val }, start, i);
      continue;
    }
    if (ch === '#') {
      const err = ERRORS.find((e) => s.startsWith(e, i) || s.slice(i, i + e.length).toUpperCase() === e);
      if (err && (operandExpected() || err === '#REF!')) {
        if (err === '#REF!') {
          const r = readRefAt(s, i)!;
          push({ type: 'ref', text: s.slice(start, r.end), ref: r.ref, prefix: {} }, start, r.end);
          i = r.end;
          continue;
        }
        i += err.length;
        push({ type: 'err', text: err, value: err }, start, i);
        continue;
      }
      i++;
      push({ type: 'op', text: '#' }, start, i); // spill operator
      continue;
    }
    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(s[i + 1] ?? ''))) {
      // row range like 3:5 ?
      const rr = /^\$?\d+:\$?\d+/.test(s.slice(i)) ? readRefAt(s, i) : null;
      if (rr && rr.ref.kind === 'rows') {
        push({ type: 'ref', text: s.slice(start, rr.end), ref: rr.ref, prefix: {} }, start, rr.end);
        i = rr.end;
        continue;
      }
      // sheet names may start with a digit: 2019!A1
      const pre = readPrefixAt(s, i);
      if (pre) {
        const r = readRefAt(s, pre.end);
        if (r) {
          push({ type: 'ref', text: s.slice(start, r.end), ref: r.ref, prefix: pre.prefix }, start, r.end);
          i = r.end;
          continue;
        }
      }
      const m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(s.slice(i))!;
      i += m[0].length;
      push({ type: 'num', text: m[0], value: Number(m[0]) }, start, i);
      continue;
    }
    if (ch === "'" || ch === '[' || IDENT_START.test(ch) || ch === '$') {
      // 1. sheet-prefixed reference or name
      const pre = readPrefixAt(s, i);
      if (pre) {
        const r = readRefAt(s, pre.end);
        if (r) {
          i = r.end;
          push({ type: 'ref', text: s.slice(start, i), ref: r.ref, prefix: pre.prefix }, start, i);
          continue;
        }
        const nm = /^[A-Za-z_\\\u00C0-\uFFFF][A-Za-z0-9_.\\?\u00C0-\uFFFF]*/.exec(s.slice(pre.end));
        if (nm) {
          i = pre.end + nm[0].length;
          push({ type: 'name', text: s.slice(start, i), raw: nm[0], prefix: pre.prefix }, start, i);
          continue;
        }
        throw new FormulaSyntaxError(`Cannot parse reference at "${s.slice(start, start + 20)}"`);
      }
      if (ch === '[') {
        // [@Col] / [[#This Row],[Col]] structured reference to the containing table
        const end = readBracketed(s, i);
        push({ type: 'structref', text: s.slice(start, end), table: '', spec: s.slice(start + 1, end - 1) }, start, end);
        i = end;
        continue;
      }
      if (ch === "'") throw new FormulaSyntaxError('Unterminated quoted sheet name');
      // 2. plain reference
      const r = readRefAt(s, i);
      if (r) {
        i = r.end;
        push({ type: 'ref', text: s.slice(start, i), ref: r.ref, prefix: {} }, start, i);
        continue;
      }
      // 3. identifier: function, boolean, name or structured ref
      const m = /^[A-Za-z_\\\u00C0-\uFFFF][A-Za-z0-9_.\\?\u00C0-\uFFFF]*/.exec(s.slice(i));
      if (!m) throw new FormulaSyntaxError(`Unexpected character "${ch}"`);
      const ident = m[0];
      let j = i + ident.length;
      if (s[j] === '(') {
        push({ type: 'func', text: s.slice(start, j + 1), raw: ident, fname: normaliseFunctionName(ident) }, start, j + 1);
        i = j + 1;
        continue;
      }
      if (s[j] === '[') {
        const end = readBracketed(s, j);
        push({ type: 'structref', text: s.slice(start, end), table: ident, spec: s.slice(j + 1, end - 1) }, start, end);
        i = end;
        continue;
      }
      i = j;
      if (/^(TRUE|FALSE)$/i.test(ident)) push({ type: 'bool', text: ident, value: ident.toUpperCase() === 'TRUE' }, start, i);
      else push({ type: 'name', text: ident, raw: ident, prefix: {} }, start, i);
      continue;
    }
    // operators & punctuation
    const two = s.slice(i, i + 2);
    if (two === '<>' || two === '<=' || two === '>=') {
      i += 2;
      push({ type: 'op', text: two }, start, i);
      continue;
    }
    i++;
    switch (ch) {
      case '+': case '-': case '*': case '/': case '^': case '&': case '=': case '<': case '>': case '%': case ':': case '@':
        push({ type: 'op', text: ch }, start, i);
        break;
      case '(':
        push({ type: 'lparen', text: ch }, start, i);
        break;
      case ')':
        push({ type: 'rparen', text: ch }, start, i);
        break;
      case ',':
        push({ type: 'comma', text: ch }, start, i);
        break;
      case ';':
        push({ type: 'semicolon', text: ch }, start, i);
        break;
      case '{':
        push({ type: 'lbrace', text: ch }, start, i);
        break;
      case '}':
        push({ type: 'rbrace', text: ch }, start, i);
        break;
      default:
        throw new FormulaSyntaxError(`Unexpected character "${ch}" at ${start}`);
    }
  }
  return out;
}

function shiftPart(n: number, abs: boolean, d: number, max: number): number | null {
  if (abs) return n;
  const v = n + d;
  return v < 1 || v > max ? null : v;
}

/** Serialise a reference part back to A1 text. */
export function refPartText(r: RefPart): string {
  const col = (c: number, abs: boolean) => (abs ? '$' : '') + numToColLocal(c);
  const row = (n: number, abs: boolean) => (abs ? '$' : '') + n;
  switch (r.kind) {
    case 'cell': return col(r.c1, r.c1Abs) + row(r.r1, r.r1Abs);
    case 'area': return col(r.c1, r.c1Abs) + row(r.r1, r.r1Abs) + ':' + col(r.c2, r.c2Abs) + row(r.r2, r.r2Abs);
    case 'cols': return col(r.c1, r.c1Abs) + ':' + col(r.c2, r.c2Abs);
    case 'rows': return row(r.r1, r.r1Abs) + ':' + row(r.r2, r.r2Abs);
    case 'refError': return '#REF!';
  }
}

function numToColLocal(n: number): string {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function prefixText(p: SheetPrefix | undefined): string {
  if (!p || (p.sheet === undefined && p.external === undefined)) return '';
  let inner = '';
  if (p.external !== undefined) inner += /^\d+$/.test(p.external) ? `[${p.external}]` : p.external.includes('[') ? p.external : `[${p.external}]`;
  if (p.sheet !== undefined) inner += p.sheet + (p.sheet2 !== undefined ? ':' + p.sheet2 : '');
  const needsQuote = !/^(\[[^\]]+\])?[A-Za-z_][A-Za-z0-9_.]*(:[A-Za-z_][A-Za-z0-9_.]*)?$/.test(inner);
  return (needsQuote ? `'${inner.replace(/'/g, "''")}'` : inner) + '!';
}

/**
 * Translate a formula by (dRow, dCol) as Excel does for shared formulas and
 * copy/paste: relative parts move, absolute parts stay, overflow gives #REF!.
 */
export function shiftFormula(formula: string, dRow: number, dCol: number): string {
  if (dRow === 0 && dCol === 0) return formula;
  return compileShift(formula)(dRow, dCol);
}

/**
 * Tokenize once, translate many times (conditional-format formulas installed for every cell
 * of a range): returns a function giving the formula shifted by (dRow, dCol).
 */
export function compileShift(formula: string): (dRow: number, dCol: number) => string {
  const toks = tokenize(formula);
  const lead = formula.startsWith('=') ? '=' : '';
  return (dRow: number, dCol: number) => {
    if (dRow === 0 && dCol === 0) return formula;
    let out = lead;
    for (const t of toks) {
      if (t.type !== 'ref' || !t.ref || t.ref.kind === 'refError') {
        out += t.text;
        continue;
      }
      const r = t.ref;
      const n: RefPart = { ...r };
      let bad = false;
      if (r.kind !== 'cols') {
        const a = shiftPart(r.r1, r.r1Abs, dRow, MAX_ROW), b = shiftPart(r.r2, r.r2Abs, dRow, MAX_ROW);
        if (a === null || b === null) bad = true; else { n.r1 = a; n.r2 = b; }
      }
      if (r.kind !== 'rows') {
        const a = shiftPart(r.c1, r.c1Abs, dCol, MAX_COL), b = shiftPart(r.c2, r.c2Abs, dCol, MAX_COL);
        if (a === null || b === null) bad = true; else { n.c1 = a; n.c2 = b; }
      }
      // keep the original prefix text verbatim
      const prefixRaw = t.text.slice(0, t.text.length - refPartText(r).length);
      out += bad ? prefixRaw + '#REF!' : prefixRaw + refPartText(n);
    }
    return out;
  };
}
