/**
 * Small Excel formula evaluator for the in-memory fake calc core. Supports
 * arithmetic, comparison, concatenation, percent, refs/ranges (cross-sheet),
 * defined names and a handful of functions. Not meant to be complete.
 */
import type { CellValue } from '@contract';
import { tokenize, type Token } from '@shared/formulaLexer';

export class XlError {
  constructor(public code: string) {}
}
export type Scalar = CellValue | XlError;
export type Value = Scalar | Scalar[][];

type Node =
  | { k: 'lit'; v: Scalar }
  | { k: 'ref'; sheet?: string; range: string }
  | { k: 'name'; name: string }
  | { k: 'un'; op: string; a: Node }
  | { k: 'bin'; op: string; a: Node; b: Node }
  | { k: 'pct'; a: Node }
  | { k: 'call'; fn: string; args: Node[] };

export interface EvalContext {
  /** Resolve a range on a sheet to a grid of values (computing as needed). */
  range(sheet: string, range: string): Scalar[][];
  /** Resolve a defined name to a qualified ref, if any. */
  name(name: string): { sheet: string; range: string } | null;
  udf(name: string): ((...args: CellValue[]) => CellValue) | undefined;
  sheet: string;
}

export function parseFormula(formula: string): Node {
  const toks = tokenize(formula).filter((t) => t.type !== 'ws' && t.type !== 'eq');
  let i = 0;
  const peek = (): Token | undefined => toks[i];
  const isOp = (...ops: string[]) => peek()?.type === 'op' && ops.includes(peek()!.text);
  const fail = (): never => {
    throw new XlError('#NAME?');
  };

  function expr(): Node {
    return comparison();
  }
  function comparison(): Node {
    let a = concat();
    while (isOp('=', '<>', '<', '>', '<=', '>=')) {
      const op = toks[i++].text;
      a = { k: 'bin', op, a, b: concat() };
    }
    return a;
  }
  function concat(): Node {
    let a = additive();
    while (isOp('&')) {
      i++;
      a = { k: 'bin', op: '&', a, b: additive() };
    }
    return a;
  }
  function additive(): Node {
    let a = term();
    while (isOp('+', '-')) {
      const op = toks[i++].text;
      a = { k: 'bin', op, a, b: term() };
    }
    return a;
  }
  function term(): Node {
    let a = power();
    while (isOp('*', '/')) {
      const op = toks[i++].text;
      a = { k: 'bin', op, a, b: power() };
    }
    return a;
  }
  function power(): Node {
    let a = unary();
    while (isOp('^')) {
      i++;
      a = { k: 'bin', op: '^', a, b: unary() };
    }
    return a;
  }
  function unary(): Node {
    if (isOp('-', '+')) {
      const op = toks[i++].text;
      return { k: 'un', op, a: unary() };
    }
    let a = primary();
    while (isOp('%')) {
      i++;
      a = { k: 'pct', a };
    }
    return a;
  }
  function primary(): Node {
    const t = toks[i++];
    if (!t) return fail();
    switch (t.type) {
      case 'number': {
        if (t.text.endsWith('%')) return { k: 'lit', v: parseFloat(t.text) / 100 };
        return { k: 'lit', v: parseFloat(t.text) };
      }
      case 'string':
        return { k: 'lit', v: t.text.slice(1, -1).replace(/""/g, '"') };
      case 'bool':
        return { k: 'lit', v: t.text.toUpperCase() === 'TRUE' };
      case 'error':
        return { k: 'lit', v: new XlError(t.text.toUpperCase()) };
      case 'ref':
        return { k: 'ref', sheet: t.sheet, range: t.range! };
      case 'name':
        return { k: 'name', name: t.text };
      case 'func': {
        if (peek()?.type !== 'lparen') return fail();
        i++;
        const args: Node[] = [];
        if (peek()?.type !== 'rparen') {
          for (;;) {
            if (peek()?.type === 'comma' || peek()?.type === 'rparen') args.push({ k: 'lit', v: null });
            else args.push(expr());
            if (peek()?.type === 'comma') {
              i++;
              continue;
            }
            break;
          }
        }
        if (peek()?.type !== 'rparen') return fail();
        i++;
        return { k: 'call', fn: t.text.toUpperCase(), args };
      }
      case 'lparen': {
        const e = expr();
        if (peek()?.type !== 'rparen') return fail();
        i++;
        return e;
      }
      default:
        return fail();
    }
  }
  const n = expr();
  if (i < toks.length) fail();
  return n;
}

const isErr = (v: unknown): v is XlError => v instanceof XlError;

function scalar(v: Value): Scalar {
  if (Array.isArray(v)) return v[0]?.[0] ?? null;
  return v;
}
function num(v: Scalar): number | XlError {
  if (isErr(v)) return v;
  if (v === null || v === '') return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const n = Number(v);
  return Number.isFinite(n) ? n : new XlError('#VALUE!');
}
function flat(vals: Value[]): Scalar[] {
  const out: Scalar[] = [];
  for (const v of vals) {
    if (Array.isArray(v)) for (const row of v) out.push(...row);
    else out.push(v);
  }
  return out;
}
function numbersOf(vals: Value[]): number[] | XlError {
  const out: number[] = [];
  for (const v of vals) {
    if (Array.isArray(v)) {
      for (const row of v)
        for (const c of row) {
          if (isErr(c)) return c;
          if (typeof c === 'number') out.push(c);
        }
    } else {
      const n = num(v);
      if (isErr(n)) return n;
      out.push(n);
    }
  }
  return out;
}

const VOLATILE = new Set(['TODAY', 'NOW', 'RAND']);
export function isVolatileFormula(formula: string): boolean {
  return tokenize(formula).some((t) => t.type === 'func' && VOLATILE.has(t.text.toUpperCase()));
}

export const SUPPORTED_FUNCTIONS = new Set([
  'SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'ROUND', 'IF', 'ABS', 'SUMPRODUCT', 'AND', 'OR', 'NOT', 'IFERROR', 'TODAY', 'SQRT', 'PRODUCT',
]);

export function evaluate(node: Node, ctx: EvalContext): Value {
  switch (node.k) {
    case 'lit':
      return node.v;
    case 'ref':
      return ctx.range(node.sheet ?? ctx.sheet, node.range);
    case 'name': {
      const r = ctx.name(node.name);
      if (!r) return new XlError('#NAME?');
      return ctx.range(r.sheet, r.range);
    }
    case 'pct': {
      const a = num(scalar(evaluate(node.a, ctx)));
      return isErr(a) ? a : a / 100;
    }
    case 'un': {
      const a = num(scalar(evaluate(node.a, ctx)));
      if (isErr(a)) return a;
      return node.op === '-' ? -a : a;
    }
    case 'bin': {
      const av = scalar(evaluate(node.a, ctx));
      const bv = scalar(evaluate(node.b, ctx));
      if (isErr(av)) return av;
      if (isErr(bv)) return bv;
      if (node.op === '&') return `${av ?? ''}${bv ?? ''}`;
      if (['=', '<>', '<', '>', '<=', '>='].includes(node.op)) {
        const a = typeof av === 'string' ? av.toLowerCase() : (av ?? 0);
        const b = typeof bv === 'string' ? bv.toLowerCase() : (bv ?? 0);
        switch (node.op) {
          case '=': return a === b;
          case '<>': return a !== b;
          case '<': return a < b;
          case '>': return a > b;
          case '<=': return a <= b;
          default: return a >= b;
        }
      }
      const a = num(av);
      const b = num(bv);
      if (isErr(a)) return a;
      if (isErr(b)) return b;
      switch (node.op) {
        case '+': return a + b;
        case '-': return a - b;
        case '*': return a * b;
        case '/': return b === 0 ? new XlError('#DIV/0!') : a / b;
        case '^': return Math.pow(a, b);
      }
      return new XlError('#VALUE!');
    }
    case 'call':
      return call(node.fn, node.args, ctx);
  }
}

function call(fn: string, argNodes: Node[], ctx: EvalContext): Value {
  const lazy = (i: number) => (argNodes[i] ? evaluate(argNodes[i], ctx) : null);
  if (fn === 'IF') {
    const c = scalar(lazy(0));
    if (isErr(c)) return c;
    const truthy = typeof c === 'string' ? c.length > 0 : Boolean(c);
    return truthy ? scalar(lazy(1) ?? true) : argNodes.length > 2 ? scalar(lazy(2)) : false;
  }
  if (fn === 'IFERROR') {
    const v = scalar(lazy(0));
    return isErr(v) ? scalar(lazy(1)) : v;
  }
  const args = argNodes.map((n) => evaluate(n, ctx));
  const nums = () => numbersOf(args);
  switch (fn) {
    case 'SUM': {
      const n = nums();
      return isErr(n) ? n : n.reduce((s, x) => s + x, 0);
    }
    case 'PRODUCT': {
      const n = nums();
      return isErr(n) ? n : n.reduce((s, x) => s * x, 1);
    }
    case 'AVERAGE': {
      const n = nums();
      if (isErr(n)) return n;
      return n.length ? n.reduce((s, x) => s + x, 0) / n.length : new XlError('#DIV/0!');
    }
    case 'MIN': {
      const n = nums();
      return isErr(n) ? n : n.length ? Math.min(...n) : 0;
    }
    case 'MAX': {
      const n = nums();
      return isErr(n) ? n : n.length ? Math.max(...n) : 0;
    }
    case 'COUNT':
      return flat(args).filter((v) => typeof v === 'number').length;
    case 'COUNTA':
      return flat(args).filter((v) => v !== null && v !== '').length;
    case 'ABS':
    case 'SQRT': {
      const a = num(scalar(args[0] ?? null));
      if (isErr(a)) return a;
      if (fn === 'SQRT') return a < 0 ? new XlError('#NUM!') : Math.sqrt(a);
      return Math.abs(a);
    }
    case 'ROUND': {
      const a = num(scalar(args[0] ?? null));
      const d = num(scalar(args[1] ?? 0));
      if (isErr(a)) return a;
      if (isErr(d)) return d;
      const f = Math.pow(10, d);
      return Math.round(a * f) / f;
    }
    case 'SUMPRODUCT': {
      const grids = args.map((a) => (Array.isArray(a) ? a.flat() : [a]));
      const len = grids[0]?.length ?? 0;
      if (grids.some((g) => g.length !== len)) return new XlError('#VALUE!');
      let s = 0;
      for (let i = 0; i < len; i++) {
        let p = 1;
        for (const g of grids) {
          const v = g[i];
          if (isErr(v)) return v;
          p *= typeof v === 'number' ? v : 0;
        }
        s += p;
      }
      return s;
    }
    case 'AND':
    case 'OR': {
      const vals = flat(args);
      const e = vals.find(isErr);
      if (e) return e;
      const bools = vals.map((v) => Boolean(v));
      return fn === 'AND' ? bools.every(Boolean) : bools.some(Boolean);
    }
    case 'NOT':
      return !scalar(args[0] ?? null);
    case 'TODAY': {
      const now = new Date();
      const utc = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
      return Math.floor(utc / 86400000) + 25569;
    }
  }
  const udf = ctx.udf(fn);
  if (udf) {
    const flatArgs = flat(args);
    if (flatArgs.some(isErr)) return flatArgs.find(isErr)!;
    return udf(...(flatArgs as CellValue[]));
  }
  return new XlError('#NAME?');
}
