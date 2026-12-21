/**
 * Static analysis of a formula: which areas it reads, which functions it calls,
 * and whether it is volatile, dynamic (OFFSET/INDIRECT…) or uses external links.
 */
import { MAX_COL, MAX_ROW, parseArea, type Area } from '../refs.js';
import { parseFormula, walk, type Node } from './parser.js';

export const VOLATILE_FUNCTIONS = new Set(['NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'OFFSET', 'INDIRECT']);
/** Functions whose referenced cells cannot be known statically. */
export const DYNAMIC_FUNCTIONS = new Set(['OFFSET', 'INDIRECT']);

export interface PrecedentArea extends Area {
  sheet: number;
}

export interface NameDef {
  name: string;
  refersTo: string;
  /** Sheet index (engine order) the name is local to, or null for workbook scope. */
  scope: number | null;
}

export interface TableDef {
  name: string;
  sheet: number;
  area: Area;
  headerRowCount: number;
  totalsRowCount: number;
  columns: string[];
}

export interface AnalysisContext {
  sheetNames: string[];
  names: NameDef[];
  tables: TableDef[];
}

export interface FormulaInfo {
  areas: PrecedentArea[];
  functions: Set<string>;
  volatile: boolean;
  dynamic: boolean;
  external: boolean;
  /** Names referenced that resolve to defined names. */
  namesUsed: string[];
  /** Unresolvable names (not defined, not LET/LAMBDA parameters). */
  unknownNames: string[];
  parseError?: string;
  ast?: Node;
  /** Sheet names referenced (directly or through names) that are not loaded sheets. */
  missingSheets?: string[];
}

export function sheetIndexOf(ctx: AnalysisContext, name: string | undefined, home: number): number {
  if (name === undefined) return home;
  const lower = name.toLowerCase();
  return ctx.sheetNames.findIndex((s) => s.toLowerCase() === lower);
}

export function findName(ctx: AnalysisContext, name: string, home: number, explicitSheet?: number): NameDef | undefined {
  const lower = name.toLowerCase();
  const scope = explicitSheet ?? home;
  return (
    ctx.names.find((n) => n.name.toLowerCase() === lower && n.scope === scope) ??
    (explicitSheet === undefined ? ctx.names.find((n) => n.name.toLowerCase() === lower && n.scope === null) : undefined)
  );
}

function tableArea(t: TableDef, spec: string, homeRow: number): Area {
  // Conservative resolution: a specific column (or column span) over all table rows, else the whole table.
  const cols = [...spec.matchAll(/\[([^\[\]#@][^\[\]]*)\]|^@?([^\[\]#,]+)$/g)].map((m) => (m[1] ?? m[2] ?? '').trim());
  const plain = spec.replace(/^@/, '').trim();
  if (cols.length === 0 && plain && !plain.startsWith('#') && !plain.startsWith('[')) cols.push(plain);
  const idx = cols.map((c) => t.columns.findIndex((x) => x.toLowerCase() === c.replace(/^@/, '').replace(/'(.)/g, '$1').toLowerCase())).filter((i) => i >= 0);
  void homeRow;
  if (idx.length === 0) return t.area;
  const c1 = t.area.c1 + Math.min(...idx), c2 = t.area.c1 + Math.max(...idx);
  return { r1: t.area.r1, r2: t.area.r2, c1, c2 };
}

const NO_STRINGS: string[] = Object.freeze([]) as unknown as string[];
const functionSets = new Map<string, Set<string>>();

/**
 * Makes a finished FormulaInfo cheap to keep for every formula cell of a large workbook:
 * the set of function names is shared between all formulas calling the same functions,
 * empty lists are one shared array, and the syntax tree is dropped (nothing reads it later).
 * The result must be treated as read-only.
 */
function compact(info: FormulaInfo): FormulaInfo {
  const key = info.functions.size ? [...info.functions].sort().join(',') : '';
  let functions = functionSets.get(key);
  if (!functions) functionSets.set(key, (functions = info.functions));
  // A fresh object without the syntax tree (deleting the property would leave a slow, large object).
  const out: FormulaInfo = {
    areas: info.areas.slice(), // trimmed to its length
    functions,
    volatile: info.volatile,
    dynamic: info.dynamic,
    external: info.external,
    namesUsed: info.namesUsed.length ? info.namesUsed : NO_STRINGS,
    unknownNames: info.unknownNames.length ? info.unknownNames : NO_STRINGS,
  };
  if (info.parseError !== undefined) out.parseError = info.parseError;
  if (info.missingSheets) out.missingSheets = info.missingSheets;
  return out;
}

export function analyzeFormula(formula: string, home: number, ctx: AnalysisContext, homeRow = 0, _seen?: Set<string>): FormulaInfo {
  const top = _seen === undefined;
  const info = analyze(formula, home, ctx, homeRow, _seen ?? new Set());
  return top ? compact(info) : info;
}

function analyze(formula: string, home: number, ctx: AnalysisContext, homeRow: number, _seen: Set<string>): FormulaInfo {
  const info: FormulaInfo = { areas: [], functions: new Set(), volatile: false, dynamic: false, external: false, namesUsed: [], unknownNames: [] };
  let ast: Node;
  try {
    ast = parseFormula(formula);
  } catch (e) {
    info.parseError = (e as Error).message;
    info.dynamic = true;
    return info;
  }
  info.ast = ast;
  // Collect LET / LAMBDA parameter names so they are not treated as defined names.
  const locals = new Set<string>();
  walk(ast, (n) => {
    if (n.type === 'func' && (n.name === 'LET' || n.name === 'LAMBDA')) {
      const params = n.name === 'LET' ? n.args.filter((_, i) => i % 2 === 0 && i < n.args.length - 1) : n.args.slice(0, -1);
      for (const p of params) if (p.type === 'name') locals.add(p.name.toLowerCase().replace(/^_xlpm\./, ''));
    }
  });
  const missing = (name: string | undefined) => {
    if (name === undefined) return;
    (info.missingSheets ??= []).push(name);
  };
  const addArea = (sheet: number, a: Area) => {
    if (sheet < 0) { info.dynamic = true; return; }
    info.areas.push({ sheet, r1: a.r1, c1: a.c1, r2: a.r2, c2: a.c2 });
  };
  walk(ast, (n, parent) => {
    switch (n.type) {
      case 'func':
        info.functions.add(n.name);
        if (VOLATILE_FUNCTIONS.has(n.name)) info.volatile = true;
        if (DYNAMIC_FUNCTIONS.has(n.name)) info.dynamic = true;
        if (findName(ctx, n.name, home)) {
          // A named LAMBDA called like a function
          const def = findName(ctx, n.name, home)!;
          if (!_seen.has(def.name.toLowerCase())) {
            _seen.add(def.name.toLowerCase());
            merge(info, analyze(def.refersTo, def.scope ?? home, ctx, homeRow, _seen));
          }
          info.namesUsed.push(def.name);
        }
        break;
      case 'ref': {
        if (n.prefix.external !== undefined) { info.external = true; break; }
        if (n.ref.kind === 'refError') break;
        const a: Area = { r1: Math.min(n.ref.r1, n.ref.r2), r2: Math.max(n.ref.r1, n.ref.r2), c1: Math.min(n.ref.c1, n.ref.c2), c2: Math.max(n.ref.c1, n.ref.c2) };
        const s1 = sheetIndexOf(ctx, n.prefix.sheet, home);
        if (n.prefix.sheet2 !== undefined) {
          const s2 = sheetIndexOf(ctx, n.prefix.sheet2, home);
          if (s1 < 0) missing(n.prefix.sheet);
          if (s2 < 0) missing(n.prefix.sheet2);
          if (s1 < 0 || s2 < 0) { info.dynamic = true; break; }
          for (let s = Math.min(s1, s2); s <= Math.max(s1, s2); s++) addArea(s, a);
        } else {
          if (s1 < 0) missing(n.prefix.sheet);
          addArea(s1, a);
        }
        break;
      }
      case 'name': {
        if (n.prefix.external !== undefined) { info.external = true; break; }
        const bare = n.name.toLowerCase().replace(/^_xlpm\./, '');
        if (locals.has(bare)) break;
        const explicit = n.prefix.sheet !== undefined ? sheetIndexOf(ctx, n.prefix.sheet, home) : undefined;
        if (explicit !== undefined && explicit < 0) missing(n.prefix.sheet);
        const def = findName(ctx, n.name, home, explicit);
        if (!def) {
          if (!(parent && parent.type === 'call')) info.unknownNames.push(n.name);
          break;
        }
        info.namesUsed.push(def.name);
        const key = `${def.scope}:${def.name.toLowerCase()}`;
        if (_seen.has(key)) break;
        _seen.add(key);
        merge(info, analyze(def.refersTo, def.scope ?? home, ctx, homeRow, _seen));
        break;
      }
      case 'structref': {
        const t = n.table
          ? ctx.tables.find((x) => x.name.toLowerCase() === n.table.toLowerCase())
          : ctx.tables.find((x) => x.sheet === home && homeRow >= x.area.r1 && homeRow <= x.area.r2);
        if (!t) { info.dynamic = true; break; }
        addArea(t.sheet, tableArea(t, n.spec, homeRow));
        break;
      }
      default:
        break;
    }
  });
  return info;
}

function merge(into: FormulaInfo, from: FormulaInfo) {
  into.areas.push(...from.areas);
  for (const f of from.functions) into.functions.add(f);
  into.volatile ||= from.volatile;
  into.dynamic ||= from.dynamic;
  into.external ||= from.external;
  into.namesUsed.push(...from.namesUsed);
  into.unknownNames.push(...from.unknownNames);
  if (from.missingSheets) (into.missingSheets ??= []).push(...from.missingSheets);
  if (from.parseError) into.dynamic = true;
}

export function tableDefFromRaw(t: { name: string; ref: string; headerRowCount: number; totalsRowCount: number; columns: string[] }, sheet: number): TableDef {
  return { name: t.name, sheet, area: parseArea(t.ref), headerRowCount: t.headerRowCount, totalsRowCount: t.totalsRowCount, columns: t.columns };
}

export const FULL_SHEET: Area = { r1: 1, c1: 1, r2: MAX_ROW, c2: MAX_COL };
