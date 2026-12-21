import { parseFormula, type Node } from './parser.js';

export type FuncNode = Extract<Node, { type: 'func' }>;

export function childrenOf(n: Node): Node[] {
  switch (n.type) {
    case 'func': return n.args;
    case 'call': return [n.callee, ...n.args];
    case 'unary': case 'postfix': return [n.arg];
    case 'binary': return [n.left, n.right];
    case 'union': return n.items;
    case 'array': return n.rows.flat();
    case 'paren': return [n.inner];
    default: return [];
  }
}

/**
 * Rewrite function calls in a formula by source span. `replace` returns the
 * replacement text for a call (it may call `emit(arg)` to get an argument's
 * text with nested rewrites applied) or null to leave the call alone.
 */
export function rewriteCalls(src: string, replace: (n: FuncNode, emit: (n: Node) => string) => string | null, ast: Node = parseFormula(src)): string {
  const emit = (node: Node): string => {
    const repl: Array<{ start: number; end: number; text: string }> = [];
    const visit = (n: Node, isRoot: boolean) => {
      if (n.type === 'func') {
        const r = replace(n, emit);
        if (r !== null) {
          repl.push({ start: n.start, end: n.end, text: r });
          return;
        }
      }
      void isRoot;
      for (const ch of childrenOf(n)) visit(ch, false);
    };
    visit(node, true);
    let out = '';
    let pos = node.start;
    for (const x of repl.sort((a, b) => a.start - b.start)) {
      out += src.slice(pos, x.start) + x.text;
      pos = x.end;
    }
    return out + src.slice(pos, node.end);
  };
  const offset = src.startsWith('=') ? 1 : 0;
  return src.slice(0, offset) + emit(ast);
}

/**
 * Excel stores the "@" implicit-intersection operator as _xlfn.SINGLE(x) and the
 * spill reference A1# as _xlfn.ANCHORARRAY(A1). Convert them back to the operator
 * syntax users see (and that the engine understands).
 */
export function normaliseDialect(formula: string): string {
  if (!/SINGLE\s*\(|ANCHORARRAY\s*\(/i.test(formula)) return formula;
  try {
    return rewriteCalls(formula, (n, emit) => {
      if (n.name === 'SINGLE' && n.args.length === 1) {
        const a = n.args[0]!;
        const t = emit(a);
        return a.type === 'ref' || a.type === 'name' || a.type === 'structref' ? '@' + t : a.type === 'func' ? '@' + t : '(' + t + ')';
      }
      if (n.name === 'ANCHORARRAY' && n.args.length === 1) {
        const a = n.args[0]!;
        const t = emit(a);
        return a.type === 'ref' || a.type === 'name' ? t + '#' : '(' + t + ')#';
      }
      return null;
    });
  } catch {
    return formula;
  }
}
