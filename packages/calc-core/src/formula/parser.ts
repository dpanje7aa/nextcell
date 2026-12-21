/** Recursive-descent parser for Excel formulas producing an AST with source spans. */
import { FormulaSyntaxError, tokenize, type RefPart, type SheetPrefix, type Token } from './tokenizer.js';

interface Span { start: number; end: number }
export type Node = Span & (
  | { type: 'num'; value: number }
  | { type: 'str'; value: string }
  | { type: 'bool'; value: boolean }
  | { type: 'err'; value: string }
  | { type: 'missing' }
  | { type: 'ref'; prefix: SheetPrefix; ref: RefPart; text: string }
  | { type: 'name'; prefix: SheetPrefix; name: string; text: string }
  | { type: 'structref'; table: string; spec: string; text: string }
  | { type: 'func'; name: string; raw: string; args: Node[] }
  | { type: 'call'; callee: Node; args: Node[] }
  | { type: 'unary'; op: string; arg: Node }
  | { type: 'postfix'; op: string; arg: Node }
  | { type: 'binary'; op: string; left: Node; right: Node }
  | { type: 'union'; items: Node[] }
  | { type: 'array'; rows: Node[][] }
  | { type: 'paren'; inner: Node }
);

const BIN_PREC: Record<string, number> = {
  '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1,
  '&': 2,
  '+': 3, '-': 3,
  '*': 4, '/': 4,
  '^': 5,
};

const REF_PRODUCING_FUNCS = new Set(['INDEX', 'OFFSET', 'INDIRECT', 'CHOOSE', 'IF', 'IFS', 'SWITCH', 'XLOOKUP', 'LET']);

class Parser {
  private toks: Token[];
  private i = 0;
  constructor(tokens: Token[]) {
    // Whitespace is insignificant except as the intersection operator between two reference operands.
    const out: Token[] = [];
    for (let k = 0; k < tokens.length; k++) {
      const t = tokens[k]!;
      if (t.type !== 'ws') { out.push(t); continue; }
      const prev = out[out.length - 1];
      let n = k + 1;
      while (n < tokens.length && tokens[n]!.type === 'ws') n++;
      const next = tokens[n];
      const prevIsRef = prev && (prev.type === 'ref' || prev.type === 'name' || prev.type === 'structref' || prev.type === 'rparen');
      const nextIsRef = next && (next.type === 'ref' || next.type === 'name' || next.type === 'structref' || (next.type === 'func' && REF_PRODUCING_FUNCS.has(next.fname!)));
      if (prevIsRef && nextIsRef && prev.type !== 'rparen') out.push({ ...t, type: 'op', text: ' ' });
    }
    this.toks = out;
  }
  private peek(): Token | undefined { return this.toks[this.i]; }
  private next(): Token {
    const t = this.toks[this.i++];
    if (!t) throw new FormulaSyntaxError('Unexpected end of formula');
    return t;
  }
  private expect(type: Token['type'], text?: string): Token {
    const t = this.next();
    if (t.type !== type || (text !== undefined && t.text !== text)) throw new FormulaSyntaxError(`Expected ${text ?? type} but found "${t.text}"`);
    return t;
  }

  parseFormula(): Node {
    if (this.toks.length === 0) throw new FormulaSyntaxError('Empty formula');
    const n = this.parseExpr(0);
    if (this.i < this.toks.length) throw new FormulaSyntaxError(`Unexpected "${this.peek()!.text}"`);
    return n;
  }

  private parseExpr(minPrec: number): Node {
    let left = this.parseUnary();
    for (;;) {
      const t = this.peek();
      if (!t || t.type !== 'op' || !(t.text in BIN_PREC)) break;
      const prec = BIN_PREC[t.text]!;
      if (prec < minPrec) break;
      this.i++;
      // all binary operators are left-associative in Excel (including ^)
      const right = this.parseExpr(prec + 1);
      left = { type: 'binary', op: t.text, left, right, start: left.start, end: right.end };
    }
    return left;
  }

  private parseUnary(): Node {
    const t = this.peek();
    if (t && t.type === 'op' && (t.text === '-' || t.text === '+')) {
      this.i++;
      const arg = this.parseUnary();
      return { type: 'unary', op: t.text, arg, start: t.start, end: arg.end };
    }
    if (t && t.type === 'op' && t.text === '@') {
      this.i++;
      const arg = this.parseUnary();
      return { type: 'unary', op: '@', arg, start: t.start, end: arg.end };
    }
    return this.parsePostfix();
  }

  private parsePostfix(): Node {
    let n = this.parseRefExpr();
    for (;;) {
      const t = this.peek();
      if (t && t.type === 'op' && (t.text === '%' || t.text === '#')) {
        this.i++;
        n = { type: 'postfix', op: t.text, arg: n, start: n.start, end: t.end };
        continue;
      }
      break;
    }
    return n;
  }

  /** Reference operators: ':' (range) binds tightest, then ' ' (intersection). */
  private parseRefExpr(): Node {
    let left = this.parseRange();
    for (;;) {
      const t = this.peek();
      if (t && t.type === 'op' && t.text === ' ') {
        this.i++;
        const right = this.parseRange();
        left = { type: 'binary', op: ' ', left, right, start: left.start, end: right.end };
        continue;
      }
      break;
    }
    return left;
  }

  private parseRange(): Node {
    let left = this.parsePrimary();
    for (;;) {
      const t = this.peek();
      if (t && t.type === 'op' && t.text === ':') {
        this.i++;
        const right = this.parsePrimary();
        left = { type: 'binary', op: ':', left, right, start: left.start, end: right.end };
        continue;
      }
      break;
    }
    return left;
  }

  private parseArgs(): { args: Node[]; end: number } {
    const args: Node[] = [];
    let t = this.peek();
    if (t && t.type === 'rparen') {
      this.i++;
      return { args, end: t.end };
    }
    for (;;) {
      t = this.peek();
      if (t && (t.type === 'comma' || t.type === 'rparen')) {
        args.push({ type: 'missing', start: t.start, end: t.start });
      } else {
        args.push(this.parseExpr(0));
      }
      const sep = this.next();
      if (sep.type === 'comma') continue;
      if (sep.type === 'rparen') return { args, end: sep.end };
      throw new FormulaSyntaxError(`Expected , or ) but found "${sep.text}"`);
    }
  }

  private parsePrimary(): Node {
    const t = this.next();
    let node: Node;
    switch (t.type) {
      case 'num': node = { type: 'num', value: t.value as number, start: t.start, end: t.end }; break;
      case 'str': node = { type: 'str', value: t.value as string, start: t.start, end: t.end }; break;
      case 'bool': node = { type: 'bool', value: t.value as boolean, start: t.start, end: t.end }; break;
      case 'err': node = { type: 'err', value: t.value as string, start: t.start, end: t.end }; break;
      case 'ref': node = { type: 'ref', prefix: t.prefix ?? {}, ref: t.ref!, text: t.text, start: t.start, end: t.end }; break;
      case 'name': node = { type: 'name', prefix: t.prefix ?? {}, name: t.raw!, text: t.text, start: t.start, end: t.end }; break;
      case 'structref': node = { type: 'structref', table: t.table ?? '', spec: t.spec ?? '', text: t.text, start: t.start, end: t.end }; break;
      case 'func': {
        const { args, end } = this.parseArgs();
        node = { type: 'func', name: t.fname!, raw: t.raw!, args, start: t.start, end };
        break;
      }
      case 'lparen': {
        const first = this.parseExpr(0);
        const items = [first];
        while (this.peek()?.type === 'comma') {
          this.i++;
          items.push(this.parseExpr(0));
        }
        const close = this.expect('rparen');
        node = items.length > 1
          ? { type: 'union', items, start: t.start, end: close.end }
          : { type: 'paren', inner: first, start: t.start, end: close.end };
        break;
      }
      case 'lbrace': {
        const rows: Node[][] = [[]];
        for (;;) {
          rows[rows.length - 1]!.push(this.parseUnary());
          const sep = this.next();
          if (sep.type === 'comma') continue;
          if (sep.type === 'semicolon') { rows.push([]); continue; }
          if (sep.type === 'rbrace') { node = { type: 'array', rows, start: t.start, end: sep.end }; break; }
          throw new FormulaSyntaxError(`Unexpected "${sep.text}" in array constant`);
        }
        break;
      }
      default:
        throw new FormulaSyntaxError(`Unexpected "${t.text}"`);
    }
    // immediate invocation: LAMBDA(x, x+1)(2)
    while (this.peek()?.type === 'lparen' && (node.type === 'func' || node.type === 'call' || node.type === 'name')) {
      this.i++;
      const { args, end } = this.parseArgs();
      node = { type: 'call', callee: node, args, start: node.start, end };
    }
    return node;
  }
}

export function parseFormula(formula: string): Node {
  return new Parser(tokenize(formula)).parseFormula();
}

export function walk(node: Node, visit: (n: Node, parent: Node | null) => void, parent: Node | null = null): void {
  visit(node, parent);
  switch (node.type) {
    case 'func': case 'call':
      if (node.type === 'call') walk(node.callee, visit, node);
      for (const a of node.args) walk(a, visit, node);
      break;
    case 'unary': case 'postfix': walk(node.arg, visit, node); break;
    case 'binary': walk(node.left, visit, node); walk(node.right, visit, node); break;
    case 'union': for (const a of node.items) walk(a, visit, node); break;
    case 'array': for (const r of node.rows) for (const a of r) walk(a, visit, node); break;
    case 'paren': walk(node.inner, visit, node); break;
    default: break;
  }
}

/** Upper-case function names called anywhere in the formula. */
export function functionNames(node: Node): Set<string> {
  const out = new Set<string>();
  walk(node, (n) => { if (n.type === 'func') out.add(n.name); });
  return out;
}
