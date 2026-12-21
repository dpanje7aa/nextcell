/**
 * Excel formula lexer. Used by the renderer for coloured reference tokens and
 * by the in-memory fake calc core's evaluator. Tolerant: never throws.
 */
import { splitSheet } from './a1';

export type TokenType =
  | 'eq'
  | 'ref'
  | 'name'
  | 'func'
  | 'number'
  | 'string'
  | 'bool'
  | 'error'
  | 'op'
  | 'lparen'
  | 'rparen'
  | 'comma'
  | 'ws'
  | 'unknown';

export interface Token {
  type: TokenType;
  text: string;
  start: number;
  end: number;
  /** For refs: sheet (unquoted) if qualified. */
  sheet?: string;
  /** For refs: range text without sheet and without $ signs, e.g. "A1:B4". */
  range?: string;
}

const SHEET_UNQUOTED = "[A-Za-z_][A-Za-z0-9_.]*";
const CELL = "\\$?[A-Za-z]{1,3}\\$?\\d{1,7}";
const REF_RE = new RegExp(
  `^(?:(?:'(?:[^']|'')+'|${SHEET_UNQUOTED})!)?${CELL}(?::${CELL})?(?![A-Za-z0-9_(])`,
);
const COLRANGE_RE = new RegExp(`^(?:(?:'(?:[^']|'')+'|${SHEET_UNQUOTED})!)?\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}(?![A-Za-z0-9_(])`);
const NUMBER_RE = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?%?/;
const IDENT_RE = /^[A-Za-z_\\][A-Za-z0-9_.]*/;
const ERROR_RE = /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|GETTING_DATA)/i;

export function tokenize(formula: string): Token[] {
  const out: Token[] = [];
  let i = 0;
  const push = (type: TokenType, text: string, extra: Partial<Token> = {}) => {
    out.push({ type, text, start: i, end: i + text.length, ...extra });
    i += text.length;
  };
  if (formula.startsWith('=')) push('eq', '=');
  while (i < formula.length) {
    const rest = formula.slice(i);
    const ch = rest[0];
    let m: RegExpExecArray | null;
    if (/\s/.test(ch)) {
      push('ws', /^\s+/.exec(rest)![0]);
    } else if (ch === '"') {
      let j = 1;
      while (j < rest.length) {
        if (rest[j] === '"') {
          if (rest[j + 1] === '"') j += 2;
          else break;
        } else j++;
      }
      push('string', rest.slice(0, Math.min(j + 1, rest.length)));
    } else if ((m = REF_RE.exec(rest)) || (m = COLRANGE_RE.exec(rest))) {
      const { sheet, rest: r } = splitSheet(m[0]);
      push('ref', m[0], { sheet, range: r.replace(/\$/g, '').toUpperCase() });
    } else if ((m = NUMBER_RE.exec(rest))) {
      push('number', m[0]);
    } else if ((m = ERROR_RE.exec(rest))) {
      push('error', m[0]);
    } else if ((m = IDENT_RE.exec(rest))) {
      const word = m[0];
      const after = formula.slice(i + word.length);
      if (/^\s*\(/.test(after)) push('func', word);
      else if (/^(TRUE|FALSE)$/i.test(word)) push('bool', word);
      else push('name', word);
    } else if (ch === "'") {
      // Quoted sheet that did not match a ref (malformed): consume to closing quote.
      const j = rest.indexOf("'", 1);
      push('unknown', j > 0 ? rest.slice(0, j + 1) : rest);
    } else if (ch === '(') push('lparen', ch);
    else if (ch === ')') push('rparen', ch);
    else if (ch === ',' || ch === ';') push('comma', ch);
    else if ((m = /^(<=|>=|<>|[-+*/^&=<>%:])/.exec(rest))) push('op', m[0]);
    else push('unknown', ch);
  }
  return out;
}

/** Distinct references in a formula, in order of first appearance. */
export function extractRefs(formula: string, defaultSheet?: string): { sheet?: string; range: string; text: string }[] {
  const seen = new Set<string>();
  const refs: { sheet?: string; range: string; text: string }[] = [];
  for (const t of tokenize(formula)) {
    if (t.type !== 'ref') continue;
    const sheet = t.sheet ?? defaultSheet;
    const key = `${sheet ?? ''}!${t.range}`;
    if (seen.has(key)) continue;
    seen.add(key);
    refs.push({ sheet, range: t.range!, text: t.text });
  }
  return refs;
}
