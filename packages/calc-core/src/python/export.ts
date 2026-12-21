/**
 * exportPython(): compile the workbook's formulas into a standalone Python 3.9
 * script (standard library only). Each formula becomes a Python function; the
 * script evaluates them in dependency order (with Excel-style iteration for
 * circular references when the workbook enables it) and prints JSON.
 *
 * Anything the runtime cannot reproduce exactly compiles to unsupported(...),
 * which raises at evaluation time instead of producing a wrong number.
 */
import type { EngineValue } from '../engine/engine.js';
import { findName, sheetIndexOf, type AnalysisContext } from '../formula/analyze.js';
import { parseFormula, type Node } from '../formula/parser.js';
import { compareKeys, type DepGraph } from '../graph/depgraph.js';
import { ColumnIndex, Coverage, lowerBound } from '../graph/ranges.js';
import { cellKey, formatCell, parseKey, type Area } from '../refs.js';
import { PY_RUNTIME } from './runtime.js';

export interface PythonExportInput {
  sheetNames: string[];
  formulas: Map<string, string>;
  graph: DepGraph;
  ctx: AnalysisContext;
  date1904: boolean;
  iterate?: boolean;
  /** Cells where the host breaks circular references (iterative calculation), seeded with 0. */
  cuts?: string[];
  constants: (key: string) => EngineValue;
  populated: (sheet: number) => Set<string>;
  arrayChildren: Set<string>;
  /** Array formula cells (top-left and the rest of each range) -> top-left key. */
  arrayMasterOf?: Map<string, string>;
  /** Formula cells the host could not reconstruct (key -> reason); never inputs. */
  opaqueFormulas?: Map<string, string>;
  /** Lower-cased names of sheets in the file that are not loaded (macro/dialog/chart sheets). */
  notLoadedSheets?: Map<string, string>;
  /** Dynamic-array ranges as saved; their spill may grow down and right after an input changes. */
  dynamicArrays?: Array<{ sheet: number; area: Area }>;
  sourceName: string;
}

/** Excel function -> Python runtime function. */
const PY_FUNCS: Record<string, string> = {
  SUM: 'SUM', PRODUCT: 'PRODUCT', AVERAGE: 'AVERAGE', MIN: 'MIN', MAX: 'MAX', COUNT: 'COUNT', COUNTA: 'COUNTA',
  COUNTBLANK: 'COUNTBLANK', MEDIAN: 'MEDIAN', 'VAR.S': 'VAR_S', VAR: 'VAR_S', 'VAR.P': 'VAR_P', VARP: 'VAR_P',
  'STDEV.S': 'STDEV_S', STDEV: 'STDEV_S', 'STDEV.P': 'STDEV_P', STDEVP: 'STDEV_P', DEVSQ: 'DEVSQ', AVEDEV: 'AVEDEV',
  SUMSQ: 'SUMSQ', LARGE: 'LARGE', SMALL: 'SMALL', ROUND: 'ROUND', ROUNDUP: 'ROUNDUP', ROUNDDOWN: 'ROUNDDOWN',
  INT: 'INT', TRUNC: 'TRUNC', ABS: 'ABS', SIGN: 'SIGN', SQRT: 'SQRT', EXP: 'EXP', LN: 'LN', LOG10: 'LOG10', LOG: 'LOG',
  POWER: 'POWER', MOD: 'MOD', PI: 'PI', FACT: 'FACT', CEILING: 'CEILING', FLOOR: 'FLOOR',
  'NORM.S.DIST': 'NORM_S_DIST', NORMSDIST: 'NORMSDIST', 'NORM.DIST': 'NORM_DIST', NORMDIST: 'NORM_DIST',
  AND: 'AND', OR: 'OR', XOR: 'XOR', NOT: 'NOT', TRUE: 'TRUE', FALSE: 'FALSE', NA: 'NA', N: 'N', T: 'T',
  CONCATENATE: 'CONCATENATE', CONCAT: 'CONCAT', LEN: 'LEN', LEFT: 'LEFT', RIGHT: 'RIGHT', MID: 'MID', UPPER: 'UPPER',
  LOWER: 'LOWER', TRIM: 'TRIM', SUBSTITUTE: 'SUBSTITUTE', REPT: 'REPT', EXACT: 'EXACT', FIND: 'FIND', SEARCH: 'SEARCH',
  VALUE: 'VALUE', DATE: 'DATE', YEAR: 'YEAR', MONTH: 'MONTH', DAY: 'DAY', EOMONTH: 'EOMONTH', EDATE: 'EDATE',
  VLOOKUP: 'VLOOKUP', HLOOKUP: 'HLOOKUP', MATCH: 'MATCH', INDEX: 'INDEX', XLOOKUP: 'XLOOKUP',
  SUMIF: 'SUMIF', SUMIFS: 'SUMIFS', COUNTIF: 'COUNTIF', COUNTIFS: 'COUNTIFS', AVERAGEIF: 'AVERAGEIF', AVERAGEIFS: 'AVERAGEIFS',
  SUMPRODUCT: 'SUMPRODUCT', NPV: 'NPV', PV: 'PV', FV: 'FV', PMT: 'PMT', NPER: 'NPER', IRR: 'IRR',
};
/** Functions whose reference arguments are passed as ranges (so empty/text cells are skipped like Excel). */
const RANGE_ARG_FUNCS = new Set(['SUM', 'PRODUCT', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'COUNTBLANK', 'MEDIAN', 'VAR.S', 'VAR', 'VAR.P', 'VARP', 'STDEV.S', 'STDEV', 'STDEV.P', 'STDEVP', 'DEVSQ', 'AVEDEV', 'SUMSQ', 'LARGE', 'SMALL', 'AND', 'OR', 'XOR', 'CONCAT', 'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS', 'SUMPRODUCT', 'NPV', 'IRR', 'VLOOKUP', 'HLOOKUP', 'MATCH', 'INDEX', 'XLOOKUP']);
const LAZY_FUNCS = new Set(['IF', 'IFERROR', 'IFNA', 'IFS', 'CHOOSE']);
const THUNK_FUNCS = new Set(['ISERROR', 'ISERR', 'ISNA', 'ISNUMBER', 'ISTEXT', 'ISNONTEXT', 'ISLOGICAL', 'ISBLANK']);
const BINOPS: Record<string, string> = { '+': 'add', '-': 'sub', '*': 'mul', '/': 'div', '^': 'power', '&': 'concat', '=': 'eq', '<>': 'ne', '<': 'lt', '<=': 'le', '>': 'gt', '>=': 'ge' };

export function pyNum(x: number): string {
  if (Number.isNaN(x)) return "float('nan')";
  if (!Number.isFinite(x)) return x > 0 ? "float('inf')" : "-float('inf')";
  const s = String(x);
  return /^-?\d+$/.test(s) ? s + '.0' : s;
}
const pyStr = (s: string) => JSON.stringify(s);
const unsup = (why: string) => `unsupported(${pyStr(why)})`;

interface CompileCtx {
  home: number;
  row: number;
  col: number;
  depth: number;
  usedUnsupported: Set<string>;
}

class Compiler {
  private maxRow = new Map<number, number>();
  private maxCol = new Map<number, number>();
  constructor(private input: PythonExportInput) {
    for (let s = 0; s < input.sheetNames.length; s++) {
      let mr = 0, mc = 0;
      for (const rc of input.populated(s)) {
        const [r, c] = rc.split(':').map(Number) as [number, number];
        if (r > mr) mr = r;
        if (c > mc) mc = c;
      }
      this.maxRow.set(s, mr);
      this.maxCol.set(s, mc);
    }
  }

  clip(sheet: number, a: Area): Area | null {
    const r2 = Math.min(a.r2, this.maxRow.get(sheet) ?? 0);
    const c2 = Math.min(a.c2, this.maxCol.get(sheet) ?? 0);
    if (r2 < a.r1 || c2 < a.c1) return null;
    return { r1: a.r1, c1: a.c1, r2, c2 };
  }

  private refExpr(n: Extract<Node, { type: 'ref' }>, cx: CompileCtx, asRange: boolean): string {
    if (n.prefix.external !== undefined) return unsup('reference to another workbook');
    if (n.prefix.sheet2 !== undefined) return unsup('3D reference across sheets');
    if (n.ref.kind === 'refError') return 'ErrVal("#REF!")';
    const s = sheetIndexOf(this.input.ctx, n.prefix.sheet, cx.home);
    if (s < 0) {
      if (n.prefix.sheet !== undefined && this.input.notLoadedSheets?.has(n.prefix.sheet.toLowerCase())) return unsup(`reference to sheet ${n.prefix.sheet}, which is not loaded (macro/dialog/chart sheet)`);
      return 'errv("#REF!")';
    }
    const a: Area = { r1: Math.min(n.ref.r1, n.ref.r2), r2: Math.max(n.ref.r1, n.ref.r2), c1: Math.min(n.ref.c1, n.ref.c2), c2: Math.max(n.ref.c1, n.ref.c2) };
    return this.areaExpr(s, a, asRange || n.ref.kind !== 'cell');
  }

  private areaExpr(s: number, a: Area, asRange: boolean): string {
    if (!asRange && a.r1 === a.r2 && a.c1 === a.c2) return `ref(${s}, ${a.r1}, ${a.c1})`;
    const nr = a.r2 - a.r1 + 1, nc = a.c2 - a.c1 + 1;
    const c = this.clip(s, a);
    if (!c) return `Range([], ${nr}, ${nc})`;
    if ((c.r2 - c.r1 + 1) * (c.c2 - c.c1 + 1) > 1_000_000) return unsup('range larger than one million cells');
    const clipped = c.r2 !== a.r2 || c.c2 !== a.c2;
    // A clipped range keeps its true shape; the cells beyond the used area are empty.
    return clipped ? `rng(${s}, ${c.r1}, ${c.c1}, ${c.r2}, ${c.c2}, ${nr}, ${nc})` : `rng(${s}, ${c.r1}, ${c.c1}, ${c.r2}, ${c.c2})`;
  }

  /** Static area of a reference-valued node (for ROW/COLUMN/ROWS/COLUMNS and the ':' operator). */
  private staticArea(n: Node, cx: CompileCtx): { sheet: number; area: Area } | null {
    if (n.type === 'ref' && n.prefix.external === undefined && n.prefix.sheet2 === undefined && n.ref.kind !== 'refError') {
      const s = sheetIndexOf(this.input.ctx, n.prefix.sheet, cx.home);
      if (s < 0) return null;
      return { sheet: s, area: { r1: Math.min(n.ref.r1, n.ref.r2), r2: Math.max(n.ref.r1, n.ref.r2), c1: Math.min(n.ref.c1, n.ref.c2), c2: Math.max(n.ref.c1, n.ref.c2) } };
    }
    if (n.type === 'name') {
      const def = this.nameDef(n, cx);
      if (!def) return null;
      try {
        return this.staticArea(parseFormula(def.refersTo), { ...cx, home: def.scope ?? cx.home });
      } catch {
        return null;
      }
    }
    if (n.type === 'binary' && n.op === ':') {
      const a = this.staticArea(n.left, cx), b = this.staticArea(n.right, cx);
      if (a && b && a.sheet === b.sheet) {
        return { sheet: a.sheet, area: { r1: Math.min(a.area.r1, b.area.r1), c1: Math.min(a.area.c1, b.area.c1), r2: Math.max(a.area.r2, b.area.r2), c2: Math.max(a.area.c2, b.area.c2) } };
      }
    }
    if (n.type === 'paren') return this.staticArea(n.inner, cx);
    return null;
  }

  private nameDef(n: Extract<Node, { type: 'name' }>, cx: CompileCtx) {
    const explicit = n.prefix.sheet !== undefined ? sheetIndexOf(this.input.ctx, n.prefix.sheet, cx.home) : undefined;
    return findName(this.input.ctx, n.name, cx.home, explicit);
  }

  compile(n: Node, cx: CompileCtx, asRange = false): string {
    switch (n.type) {
      case 'num': return pyNum(n.value);
      case 'str': return pyStr(n.value);
      case 'bool': return n.value ? 'True' : 'False';
      case 'err': return `ErrVal(${pyStr(n.value)})`;
      case 'missing': return 'MISSING';
      case 'ref': return this.refExpr(n, cx, asRange);
      case 'name': {
        if (n.prefix.external !== undefined) return unsup('name defined in another workbook');
        if (/^_xlpm\./i.test(n.name)) return unsup('LET/LAMBDA parameters');
        const def = this.nameDef(n, cx);
        if (!def) return 'errv("#NAME?")';
        if (cx.depth > 20) return unsup('deeply nested defined names');
        try {
          return '(' + this.compile(parseFormula(def.refersTo), { ...cx, home: def.scope ?? cx.home, depth: cx.depth + 1 }, asRange) + ')';
        } catch (e) {
          return unsup(`defined name ${def.name} could not be parsed`);
        }
      }
      case 'structref': return unsup('structured table reference');
      case 'array': return `Range([${n.rows.map((r) => '[' + r.map((x) => this.compile(x, cx)).join(', ') + ']').join(', ')}])`;
      case 'paren': return '(' + this.compile(n.inner, cx, asRange) + ')';
      case 'union': return unsup('union of references');
      case 'call': return unsup('LAMBDA invocation');
      case 'unary':
        if (n.op === '-') return `neg(${this.compile(n.arg, cx)})`;
        if (n.op === '+') return this.compile(n.arg, cx, asRange);
        return `isect(${this.compile(n.arg, cx, true)})`;
      case 'postfix':
        if (n.op === '%') return `pct(${this.compile(n.arg, cx)})`;
        return unsup('spill reference (#)');
      case 'binary': {
        if (n.op === ':') {
          const a = this.staticArea(n, cx);
          return a ? this.areaExpr(a.sheet, a.area, true) : unsup('dynamic range operator');
        }
        if (n.op === ' ') return unsup('intersection operator');
        const f = BINOPS[n.op];
        if (!f) return unsup(`operator ${n.op}`);
        return `${f}(${this.compile(n.left, cx)}, ${this.compile(n.right, cx)})`;
      }
      case 'func': return this.compileFunc(n, cx);
    }
  }

  private compileFunc(n: Extract<Node, { type: 'func' }>, cx: CompileCtx): string {
    const name = n.name;
    const args = n.args;
    switch (name) {
      case 'ROW': case 'COLUMN': {
        if (args.length === 0) return pyNum(name === 'ROW' ? cx.row : cx.col);
        const a = this.staticArea(args[0]!, cx);
        if (!a) return unsup(`${name} of a dynamic reference`);
        if ((name === 'ROW' ? a.area.r1 !== a.area.r2 : a.area.c1 !== a.area.c2)) return unsup(`${name} of a multi-cell range (array result)`);
        return pyNum(name === 'ROW' ? a.area.r1 : a.area.c1);
      }
      case 'ROWS': case 'COLUMNS': {
        const a = args[0] ? this.staticArea(args[0], cx) : null;
        if (a) return pyNum(name === 'ROWS' ? a.area.r2 - a.area.r1 + 1 : a.area.c2 - a.area.c1 + 1);
        if (args[0]?.type === 'array') return pyNum(name === 'ROWS' ? args[0].rows.length : args[0].rows[0]!.length);
        return unsup(`${name} of a dynamic reference`);
      }
      case 'ISREF': return args[0] && this.staticArea(args[0], cx) ? 'True' : 'False';
      case 'TODAY': case 'NOW': case 'RAND': case 'RANDBETWEEN': case 'RANDARRAY':
        cx.usedUnsupported.add(name);
        return unsup(`volatile function ${name}`);
      case 'OFFSET': case 'INDIRECT':
        cx.usedUnsupported.add(name);
        return unsup(`dynamic reference function ${name}`);
      default: break;
    }
    if (LAZY_FUNCS.has(name)) {
      if (name === 'CHOOSE') {
        if (!args.length) return 'errv("#VALUE!")';
        return `CHOOSE(${this.compile(args[0]!, cx)}, ${args.slice(1).map((a) => `lambda: ${this.compile(a, cx)}`).join(', ')})`;
      }
      return `${name}(${args.map((a) => `lambda: ${this.compile(a, cx)}`).join(', ')})`;
    }
    if (THUNK_FUNCS.has(name)) {
      if (args.length !== 1) return 'errv("#VALUE!")';
      return `${name}(lambda: ${this.compile(args[0]!, cx)})`;
    }
    const py = PY_FUNCS[name];
    if (!py) {
      cx.usedUnsupported.add(name);
      return unsup(`function ${name}`);
    }
    const ranged = RANGE_ARG_FUNCS.has(name);
    // Excel passes errors to functions as values: wrap expressions so a raised error
    // becomes an error value the function can count, match or propagate.
    const simple = (a: Node) => ['ref', 'num', 'str', 'bool', 'err', 'missing', 'array'].includes(a.type);
    return `${py}(${args.map((a) => (simple(a) ? this.compile(a, cx, ranged) : `ev(lambda: ${this.compile(a, cx, ranged)})`)).join(', ')})`;
  }
}

function pyValue(v: EngineValue): string | null {
  switch (v.type) {
    case 'empty': return null;
    case 'number': return pyNum(v.value as number);
    case 'string': return pyStr(v.value as string);
    case 'boolean': return v.value ? 'True' : 'False';
    case 'error': return `ErrVal(${pyStr(String(v.value))})`;
  }
}

export function exportPythonScript(input: PythonExportInput): string {
  const { graph, formulas } = input;
  const compiler = new Compiler(input);
  const { order, cyclic } = graph.topoOrder();
  const lines: string[] = [];
  const usedUnsupported = new Set<string>();

  // Inputs: every populated non-formula cell that some formula can read. Ranges are
  // enumerated through a sorted per-column index of populated cells, and each column
  // interval only once (Coverage), so overlapping ranges cost O(cells read), not O(n^2).
  const inputs = new Map<string, string>();
  const popIndex = new Map<number, ColumnIndex>();
  const coverage = new Map<number, Coverage>();
  // Cells whose values come from a formula are never inputs, even when the formula is not in
  // `formulas` (array formula outputs, formulas the host could not reconstruct): treating
  // them as constants would freeze a computed value and return a stale number after --set.
  const computedElsewhere = (k: string) => input.arrayChildren.has(k) || !!input.arrayMasterOf?.has(k) || !!input.opaqueFormulas?.has(k);
  const visit = (k: string) => {
    if (formulas.has(k) || inputs.has(k) || computedElsewhere(k)) return;
    const v = pyValue(input.constants(k));
    if (v !== null) inputs.set(k, v);
  };
  for (const key of order) {
    const info = graph.info(key);
    if (!info) continue;
    for (const a of info.areas) {
      const c = compiler.clip(a.sheet, a);
      if (!c) continue;
      const pop = input.populated(a.sheet);
      if (c.r1 === c.r2 && c.c1 === c.c2) {
        if (pop.has(`${c.r1}:${c.c1}`)) visit(cellKey(a.sheet, c.r1, c.c1));
        continue;
      }
      let idx = popIndex.get(a.sheet);
      if (!idx) {
        idx = new ColumnIndex([...pop].map((rc) => rc.split(':').map(Number) as [number, number]));
        popIndex.set(a.sheet, idx);
      }
      let cov = coverage.get(a.sheet);
      if (!cov) coverage.set(a.sheet, (cov = new Coverage()));
      const cv = cov;
      idx.forEachRun(c, (col, rows, lo, hi) => {
        cv.takeGaps(col, c.r1, c.r2, (g1, g2) => {
          for (let i = lowerBound(rows, g1, lo, hi); i < hi && rows[i]! <= g2; i++) visit(cellKey(a.sheet, rows[i]!, col));
        });
      });
    }
  }

  lines.push('#!/usr/bin/env python3');
  lines.push(`# Generated by calc-core exportPython() from ${input.sourceName.replace(/[\r\n]/g, ' ')}`);
  lines.push('# Standard library only; Python 3.9+. Run: python3 -I this_file.py [--set Sheet!A1=value ...]  (prints JSON)');
  lines.push('# Formulas using functions this export cannot reproduce exactly raise Unsupported');
  lines.push('# and are reported under "unsupported" instead of returning a value.');
  lines.push(PY_RUNTIME);
  lines.push(`DATE1904 = ${input.date1904 ? 'True' : 'False'}`);
  lines.push(`ITERATE = ${input.iterate ? 'True' : 'False'}`);
  lines.push(`SHEETS = ${JSON.stringify(input.sheetNames)}`);
  lines.push('');
  lines.push('INPUTS.update({');
  for (const [k, v] of [...inputs.entries()].sort((x, y) => compareKeys(x[0], y[0]))) {
    const [s, r, c] = parseKey(k);
    lines.push(`    (${s}, ${r}, ${c}): ${v},`);
  }
  lines.push('})');
  lines.push('');

  // A dynamic array's spill can grow below and to the right of the range Excel saved; a
  // formula that reads that zone could see different cells after --set, so it raises.
  const zones = input.dynamicArrays ?? [];
  const readsSpillZone = (key: string) => {
    if (!zones.length) return false;
    for (const a of graph.info(key)?.areas ?? []) {
      for (const z of zones) {
        if (a.sheet !== z.sheet || a.r2 < z.area.r1 || a.c2 < z.area.c1) continue;
        // intersects the quadrant from the array's top-left corner, outside the saved range?
        const insideSaved = a.r1 >= z.area.r1 && a.r2 <= z.area.r2 && a.c1 >= z.area.c1 && a.c2 <= z.area.c2;
        if (!insideSaved) return true;
      }
    }
    return false;
  };
  let fi = 0;
  const opaque = [...(input.opaqueFormulas ?? new Map<string, string>()).entries()].sort((x, y) => compareKeys(x[0], y[0]));
  for (const key of [...order, ...opaque.map(([k]) => k)]) {
    const [s, r, c] = parseKey(key);
    const master = input.arrayMasterOf?.get(key);
    const f = formulas.get(key) ?? (master !== undefined ? formulas.get(master) : undefined) ?? '';
    let body: string;
    if (input.opaqueFormulas?.has(key)) {
      body = unsup(input.opaqueFormulas.get(key)!);
    } else if (master !== undefined) {
      // Array formulas (legacy Ctrl+Shift+Enter and dynamic arrays) are evaluated over the
      // whole range at once; the runtime has no array evaluation, so every cell of the array
      // (and everything that reads one) raises instead of returning a number.
      const m = parseKey(master);
      body = master === key
        ? unsup('array formula: the export does not evaluate array formulas')
        : unsup(`array formula output (part of the array formula in ${formatCell(m[1], m[2])}): the export does not evaluate array formulas`);
    } else if (readsSpillZone(key)) {
      body = unsup('reads cells a dynamic array formula can spill into when inputs change');
    } else {
      try {
        const ast = parseFormula(f);
        body = compiler.compile(ast, { home: s, row: r, col: c, depth: 0, usedUnsupported });
      } catch (e) {
        body = unsup(`formula could not be parsed: ${(e as Error).message}`);
      }
    }
    const label = `${input.sheetNames[s]}!${formatCell(r, c)}: =${f}`.replace(/[\r\n]+/g, ' ');
    lines.push(`def _f${fi}():`);
    lines.push(`    # ${label.length > 200 ? label.slice(0, 200) + '…' : label}`);
    lines.push(`    return ${body}`);
    lines.push(`FORMULAS[(${s}, ${r}, ${c})] = _f${fi}`);
    fi++;
  }
  lines.push('');
  const tuple = (k: string) => { const [s, r, c] = parseKey(k); return `(${s}, ${r}, ${c})`; };
  lines.push(`ORDER = [${[...order, ...opaque.map(([k]) => k)].map(tuple).join(', ')}]`);
  const cuts = input.iterate ? input.cuts ?? [] : [];
  const cutSet = new Set(cuts);
  const downstream = new Set<string>();
  for (const k of graph.dependents(cuts).keys()) if (!cutSet.has(k)) downstream.add(k);
  void cyclic;
  lines.push(`CUTS = [${cuts.map(tuple).join(', ')}]`);
  lines.push(`DOWNSTREAM = [${order.filter((k) => downstream.has(k)).map(tuple).join(', ')}]`);
  lines.push(`STATICALLY_UNSUPPORTED = ${JSON.stringify([...usedUnsupported].sort())}`);
  lines.push(PY_MAIN);
  return lines.join('\n') + '\n';
}

const PY_MAIN = String.raw`

MAX_ITER = 2000


def _same(a, b):
    if type(a) is float and type(b) is float:
        return a == b or abs(a - b) <= 1e-15 * abs(a)
    return a == b


def _reset():
    _CUTVAL.clear()
    _MEMO.clear()
    _UNSUP.clear()
    _INPROGRESS.clear()
    _PROV.clear()
    _RNG.clear()


def _a1(r, c):
    s = ""
    while c > 0:
        c, m = divmod(c - 1, 26)
        s = chr(65 + m) + s
    return s + str(r)


def _parse_a1(ref):
    letters = ""
    i = 0
    ref = ref.replace("$", "").upper()
    while i < len(ref) and ref[i].isalpha():
        letters += ref[i]
        i += 1
    c = 0
    for ch in letters:
        c = c * 26 + (ord(ch) - 64)
    return int(ref[i:]), c


def compute(overrides=None):
    """Recompute every formula. overrides: {("Sheet", "A1"): value} replaces input cells.
    Returns (values, unsupported) keyed by (sheet_name, "A1")."""
    _reset()
    saved = dict(INPUTS)
    try:
        if overrides:
            for (sheet, a1), v in overrides.items():
                r, c = _parse_a1(a1)
                INPUTS[(SHEETS.index(sheet), r, c)] = float(v) if type(v) is int else v
        unsup = {}

        def run(keys):
            for k in keys:
                try:
                    _compute(k)
                    unsup.pop(k, None)
                except Unsupported as e:
                    unsup[k] = str(e)

        # Circular references (iterative calculation): the cut cells act as inputs,
        # seeded with 0, and are updated from their formulas until nothing changes
        # (the same Jacobi scheme the calc-core host uses with the engine).
        _CUTVAL.clear()
        for k in CUTS:
            _CUTVAL[k] = 0.0
        run([k for k in ORDER if k not in _CUTVAL])
        if CUTS:
            for _ in range(MAX_ITER):
                new = {}
                for k in CUTS:
                    try:
                        new[k] = _run_formula(k)
                        unsup.pop(k, None)
                    except Unsupported as e:
                        unsup[k] = str(e)
                        new[k] = _CUTVAL[k]
                if all(_same(_CUTVAL[k], new[k]) for k in CUTS):
                    break
                _CUTVAL.update(new)
                for k in DOWNSTREAM:
                    _MEMO.pop(k, None)
                    _UNSUP.pop(k, None)
                _RNG.clear()
                run(DOWNSTREAM)
            for k in CUTS:
                _MEMO[k] = _CUTVAL[k]
        values = {}
        for k in ORDER:
            if k in _MEMO and k not in unsup:
                values[(SHEETS[k[0]], _a1(k[1], k[2]))] = _MEMO[k]
        reasons = dict(((SHEETS[k[0]], _a1(k[1], k[2])), v) for k, v in unsup.items())
        return values, reasons
    finally:
        INPUTS.clear()
        INPUTS.update(saved)


def _json_value(v):
    if isinstance(v, ErrVal):
        return {"type": "error", "value": v.code}
    if type(v) is bool:
        return {"type": "boolean", "value": v}
    if type(v) is str:
        return {"type": "string", "value": v}
    return {"type": "number", "value": v}


def _parse_cli_value(text):
    u = text.strip().upper()
    if u in ("TRUE", "FALSE"):
        return u == "TRUE"
    try:
        return float(text)
    except ValueError:
        return text


def _parse_overrides(argv):
    """--set Sheet!A1=value (repeatable). Only input (non-formula) cells can be set."""
    out = {}
    i = 0
    while i < len(argv):
        if argv[i] != "--set" or i + 1 >= len(argv):
            raise SystemExit("usage: python3 -I script.py [--set Sheet!A1=value ...]")
        target, sep, value = argv[i + 1].partition("=")
        sheet, bang, a1 = target.rpartition("!")
        if not sep or not bang:
            raise SystemExit("bad --set argument: " + argv[i + 1])
        if sheet.startswith("'") and sheet.endswith("'"):
            sheet = sheet[1:-1].replace("''", "'")
        if sheet not in SHEETS:
            raise SystemExit("unknown sheet: " + sheet)
        r, c = _parse_a1(a1)
        if (SHEETS.index(sheet), r, c) in FORMULAS:
            raise SystemExit("cannot override formula cell " + target)
        out[(sheet, a1)] = _parse_cli_value(value)
        i += 2
    return out


def main(overrides=None):
    values, reasons = compute(overrides)
    out = {
        "cells": [dict({"sheet": s, "ref": a1}, **_json_value(v)) for (s, a1), v in values.items()],
        "unsupported": [{"sheet": s, "ref": a1, "reason": why} for (s, a1), why in reasons.items()],
    }
    json.dump(out, sys.stdout)
    sys.stdout.write("\n")


if __name__ == "__main__":
    import threading
    sys.setrecursionlimit(200000)
    try:
        threading.stack_size(256 * 1024 * 1024)
    except (ValueError, RuntimeError):
        pass
    overrides = _parse_overrides(sys.argv[1:])
    t = threading.Thread(target=main, args=(overrides,))
    t.start()
    t.join()
`;
