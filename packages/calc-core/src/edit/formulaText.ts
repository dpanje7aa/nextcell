/** Formula-text helpers for structural edits (sheet renames, deletes) and save verification. */
import { parseFormula, type Node } from '../formula/parser.js';
import { normaliseFunctionName, prefixText, refPartText, tokenize } from '../formula/tokenizer.js';

const same = (a: string | undefined, b: string) => a !== undefined && a.toLowerCase() === b.toLowerCase();

/** Rewrite references to sheet `from` as references to `to` (refs, sheet-qualified names, 3D refs). */
export function renameSheetInFormula(formula: string, from: string, to: string): string {
  const lead = formula.startsWith('=') ? '=' : '';
  const body = lead ? formula.slice(1) : formula;
  const toks = tokenize(body);
  let changed = false;
  let out = lead;
  for (const t of toks) {
    const p = t.prefix;
    if ((t.type === 'ref' || t.type === 'name') && p && p.external === undefined && (same(p.sheet, from) || same(p.sheet2, from))) {
      const np = { ...p, sheet: same(p.sheet, from) ? to : p.sheet, sheet2: same(p.sheet2, from) ? to : p.sheet2 };
      const rest = t.text.slice(t.text.lastIndexOf('!') + 1);
      out += prefixText(np) + rest;
      changed = true;
    } else out += t.text;
  }
  return changed ? out : formula;
}

/** Whether the formula refers to sheet `name` explicitly (refs, qualified names, 3D refs). */
export function formulaMentionsSheet(formula: string, name: string): boolean {
  try {
    return tokenize(formula.startsWith('=') ? formula.slice(1) : formula).some(
      (t) => (t.type === 'ref' || t.type === 'name') && !!t.prefix && t.prefix.external === undefined && (same(t.prefix.sheet, name) || same(t.prefix.sheet2, name)),
    );
  } catch {
    return formula.toLowerCase().includes(name.toLowerCase());
  }
}

/**
 * Canonical text of a formula: whitespace, redundant parentheses, letter case of functions and
 * references, quoting of sheet names and _xlfn. prefixes do not matter. Two formulas with the same
 * canonical text compute the same thing. Falls back to the trimmed text when it cannot be parsed.
 */
export function canonicalFormula(formula: string, opts: { associative?: boolean } = {}): string {
  const body = formula.startsWith('=') ? formula.slice(1) : formula;
  let ast: Node;
  try {
    ast = parseFormula(body);
  } catch {
    return body.replace(/\s+/g, '');
  }
  const pre = (p: { external?: string; sheet?: string; sheet2?: string }) =>
    p.external !== undefined || p.sheet !== undefined ? `[${p.external ?? ''}|${(p.sheet ?? '').toLowerCase()}|${(p.sheet2 ?? '').toLowerCase()}]` : '';
  const pr = (n: Node): string => {
    switch (n.type) {
      case 'num': return String(n.value);
      case 'str': return JSON.stringify(n.value);
      case 'bool': return n.value ? 'TRUE' : 'FALSE';
      case 'err': return n.value.toUpperCase();
      case 'missing': return '';
      case 'ref': return pre(n.prefix) + refPartText(n.ref);
      case 'name': return pre(n.prefix) + n.name.toUpperCase();
      case 'structref': return `${n.table}[${n.spec}]`.toLowerCase();
      case 'func': return `${normaliseFunctionName(n.raw ?? n.name)}(${n.args.map(pr).join(',')})`;
      case 'call': return `${pr(n.callee)}(${n.args.map(pr).join(',')})`;
      case 'unary': return `(${n.op}${pr(n.arg)})`;
      // A spill reference A1# is stored in files as _xlfn.ANCHORARRAY(A1).
      case 'postfix': return n.op === '#' ? `ANCHORARRAY(${pr(n.arg)})` : `(${pr(n.arg)}${n.op})`;
      case 'binary': {
        if (opts.associative && (n.op === '+' || n.op === '-' || n.op === '*' || n.op === '/')) {
          const add = n.op === '+' || n.op === '-';
          const terms: string[] = [];
          const walk = (x: Node, inverted: boolean) => {
            if (x.type === 'paren') return walk(x.inner, inverted);
            if (x.type === 'binary' && (add ? x.op === '+' || x.op === '-' : x.op === '*' || x.op === '/')) {
              walk(x.left, inverted);
              walk(x.right, x.op === (add ? '-' : '/') ? !inverted : inverted);
              return;
            }
            terms.push(`${inverted ? (add ? '-' : '/') : add ? '+' : '*'}${pr(x)}`);
          };
          walk(n, false);
          return `${add ? 'SUM' : 'PRODUCT'}[${terms.join(',')}]`;
        }
        return `(${pr(n.left)}${n.op}${pr(n.right)})`;
      }
      case 'union': return `(${n.items.map(pr).join(',')})`;
      case 'array': return `{${n.rows.map((r) => r.map(pr).join(',')).join(';')}}`;
      case 'paren': return pr(n.inner);
    }
  };
  return pr(ast);
}
