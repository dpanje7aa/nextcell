/**
 * In-memory fake CalcCore. It ignores the file's contents and serves a canned
 * portfolio workbook (four sheets, real formulas evaluated by formulaEval.ts),
 * a canned parity report and a canned VBA inventory. Used by tests and as a
 * fallback when the real @app/calc-core is not available.
 */
import { createHash } from 'node:crypto';
import { writeFileSync } from 'node:fs';
import { basename } from 'node:path';
import type {
  CalcCore,
  CellAddress,
  CellData,
  CellValue,
  DefinedName,
  ParityIssue,
  ParityReport,
  ParityStatus,
  SetCellResult,
  SheetInfo,
  UdfImplementation,
  VbaModule,
  Workbook,
} from '@contract';
import { cellToRef, eachCell, parseCell, parseRange, rangeToText, splitSheet } from '@shared/a1';
import { extractRefs } from '@shared/formulaLexer';
import { evaluate, isVolatileFormula, parseFormula, SUPPORTED_FUNCTIONS, XlError, type Scalar } from './formulaEval';
import { tokenize } from '@shared/formulaLexer';

interface RawCell {
  input: string;
  fmt?: string;
}
type SheetData = Map<string, RawCell>;

const TICKERS: [string, number, number, number][] = [
  ['AAPL', 1200, 231.4, 0.182],
  ['MSFT', 800, 428.15, 0.141],
  ['NVDA', 1500, 138.2, 0.553],
  ['JPM', 950, 241.9, 0.214],
  ['XOM', 1100, 117.35, 0.036],
  ['UNH', 300, 512.6, -0.067],
  ['LVMH', 400, 642.1, -0.094],
  ['TSM', 700, 188.75, 0.312],
];
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const PORT = [0.021, -0.012, 0.034, 0.018, -0.026, 0.041, 0.012, -0.008, 0.027, 0.015, 0.031, 0.009];
const BENCH = [0.016, -0.009, 0.028, 0.011, -0.031, 0.035, 0.01, -0.004, 0.021, 0.012, 0.024, 0.007];

function buildSheets(): Map<string, SheetData> {
  const sheets = new Map<string, SheetData>();
  const put = (s: SheetData, ref: string, input: string | number, fmt?: string) => s.set(ref, { input: String(input), fmt });

  const inputs: SheetData = new Map();
  put(inputs, 'A1', 'Assumption');
  put(inputs, 'B1', 'Value');
  put(inputs, 'A2', 'FX USD/EUR');
  put(inputs, 'B2', 1.08, '0.0000');
  put(inputs, 'A3', 'Risk-free rate');
  put(inputs, 'B3', 0.04, '0.00%');
  put(inputs, 'A4', 'Management fee');
  put(inputs, 'B4', 0.0075, '0.00%');
  put(inputs, 'A5', 'Benchmark return');
  put(inputs, 'B5', 0.062, '0.00%');
  sheets.set('Inputs', inputs);

  const h: SheetData = new Map();
  ['Ticker', 'Shares', 'Price', 'Market Value', 'Weight', 'Return'].forEach((t, i) => put(h, cellToRef({ row: 0, col: i }), t));
  TICKERS.forEach(([t, shares, price, ret], i) => {
    const r = i + 2;
    put(h, `A${r}`, t);
    put(h, `B${r}`, shares, '#,##0');
    put(h, `C${r}`, price, '#,##0.00');
    put(h, `D${r}`, `=B${r}*C${r}`, '#,##0');
    put(h, `E${r}`, `=D${r}/$D$10`, '0.0%');
    put(h, `F${r}`, ret, '0.0%');
  });
  put(h, 'A10', 'Total');
  put(h, 'B10', '=SUM(B2:B9)', '#,##0');
  put(h, 'D10', '=SUM(D2:D9)', '#,##0');
  put(h, 'E10', '=SUM(E2:E9)', '0.0%');
  put(h, 'F10', '=SUMPRODUCT(E2:E9,F2:F9)', '0.0%');
  sheets.set('Holdings', h);

  const m: SheetData = new Map();
  ['Month', 'Portfolio', 'Benchmark', 'Cumulative', 'Active'].forEach((t, i) => put(m, cellToRef({ row: 0, col: i }), t));
  MONTHS.forEach((mon, i) => {
    const r = i + 2;
    put(m, `A${r}`, `${mon} 25`);
    put(m, `B${r}`, PORT[i], '0.0%');
    put(m, `C${r}`, BENCH[i], '0.0%');
    put(m, `D${r}`, i === 0 ? `=B${r}` : `=(1+D${r - 1})*(1+B${r})-1`, '0.0%');
    put(m, `E${r}`, `=B${r}-C${r}`, '0.0%');
  });
  sheets.set('Monthly', m);

  const s: SheetData = new Map();
  put(s, 'A1', 'Portfolio summary');
  const rows: [string, string, string][] = [
    ['Total NAV (USD)', '=Holdings!D10', '$#,##0'],
    ['Total NAV (EUR)', '=B2/Inputs!B2', '€#,##0'],
    ['Portfolio return', '=Holdings!F10', '0.00%'],
    ['Excess vs benchmark', '=B4-Inputs!B5', '0.00%'],
    ['Net return after fees', '=B4-Inputs!B4', '0.00%'],
    ['Holdings count', '=COUNT(Holdings!B2:B9)', '0'],
    ['Largest position', '=MAX(Holdings!D2:D9)', '$#,##0'],
    ['Sharpe (approx.)', '=ROUND((B4-Inputs!B3)/AnnualizedVol(Monthly!B2:B13),2)', '0.00'],
    ['IRR', '=XIRR(Monthly!B2:B13,Monthly!A2:A13)', '0.00%'],
    ['As of', '=TODAY()', 'yyyy-mm-dd'],
  ];
  rows.forEach(([label, f, fmt], i) => {
    put(s, `A${i + 2}`, label);
    put(s, `B${i + 2}`, f, fmt);
  });
  sheets.set('Summary', s);
  return sheets;
}

const NAMES: DefinedName[] = [
  { name: 'TotalNAV', refersTo: 'Summary!$B$2', scope: null },
  { name: 'FxRate', refersTo: 'Inputs!$B$2', scope: null },
  { name: 'HoldingsTable', refersTo: 'Holdings!$A$1:$F$9', scope: null },
  { name: 'MonthlyReturns', refersTo: 'Monthly!$A$1:$C$13', scope: null },
];

const VBA_SOURCE = `Attribute VB_Name = "Module1"
Public Function AnnualizedVol(r As Range) As Double
    AnnualizedVol = Application.WorksheetFunction.StDev(r) * Sqr(12)
End Function

Public Sub RefreshPrices()
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", "https://example.invalid/prices", False
    http.Send
End Sub
`;

/** Number formatting good enough for the canned formats above. */
export function formatValue(v: CellValue, fmt?: string): string {
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'string') return v;
  if (!fmt) return Number.isInteger(v) ? String(v) : String(Math.round(v * 1e6) / 1e6);
  if (fmt === 'yyyy-mm-dd') {
    const d = new Date((v - 25569) * 86400000);
    return d.toISOString().slice(0, 10);
  }
  const pct = fmt.endsWith('%');
  const dec = (/\.(0+)/.exec(fmt)?.[1].length ?? 0);
  const prefix = /^[$€£]/.test(fmt) ? fmt[0] : '';
  const n = pct ? v * 100 : v;
  const s = Math.abs(n).toLocaleString('en-US', {
    minimumFractionDigits: dec,
    maximumFractionDigits: dec,
    useGrouping: fmt.includes(','),
  });
  return `${n < 0 ? '-' : ''}${prefix}${s}${pct ? '%' : ''}`;
}

class FakeWorkbook implements Workbook {
  readonly id: string;
  private sheets = buildSheets();
  private values = new Map<string, Scalar>();
  private udfs = new Map<string, UdfImplementation>();
  private cached = new Map<string, CellValue>();

  constructor(readonly path: string) {
    this.id = createHash('sha1').update(path).digest('hex').slice(0, 12);
    // Stands in for the VBA UDF until the host registers a JS version.
    this.udfs.set('ANNUALIZEDVOL', (...xs) => {
      const n = xs.filter((x): x is number => typeof x === 'number');
      const mean = n.reduce((a, b) => a + b, 0) / n.length;
      const sd = Math.sqrt(n.reduce((a, b) => a + (b - mean) ** 2, 0) / (n.length - 1));
      return sd * Math.sqrt(12);
    });
    this.recalc();
    for (const [k, v] of this.values) this.cached.set(k, v instanceof XlError ? v.code : v);
    this.cached.set('Summary!B10', 0.0812);
    this.cached.set('Summary!B11', 46000);
  }

  private sheetOf(name: string): SheetData {
    const s = this.sheets.get(name) ?? [...this.sheets].find(([k]) => k.toLowerCase() === name.toLowerCase())?.[1];
    if (!s) throw new Error(`Unknown sheet "${name}"`);
    return s;
  }
  private canonicalSheet(name: string): string {
    if (this.sheets.has(name)) return name;
    const hit = [...this.sheets.keys()].find((k) => k.toLowerCase() === name.toLowerCase());
    if (!hit) throw new Error(`Unknown sheet "${name}"`);
    return hit;
  }

  getSheets(): SheetInfo[] {
    return [...this.sheets].map(([name, data], index) => {
      let maxR = -1;
      let maxC = -1;
      let formulaCount = 0;
      for (const [ref, c] of data) {
        const p = parseCell(ref)!;
        maxR = Math.max(maxR, p.row);
        maxC = Math.max(maxC, p.col);
        if (c.input.startsWith('=')) formulaCount++;
      }
      const usedRange = maxR < 0 ? null : rangeToText({ start: { row: 0, col: 0 }, end: { row: maxR, col: maxC } });
      return { name, index, usedRange, rowCount: maxR + 1, columnCount: maxC + 1, formulaCount };
    });
  }

  getCell(sheet: string, ref: string): CellData {
    const s = this.canonicalSheet(sheet);
    const r = ref.replace(/\$/g, '').toUpperCase();
    const raw = this.sheetOf(s).get(r);
    const v = this.values.get(`${s}!${r}`) ?? null;
    if (!raw) return { ref: r, type: 'empty', value: null, formatted: '' };
    const formula = raw.input.startsWith('=') ? raw.input : undefined;
    if (v instanceof XlError) return { ref: r, type: 'error', value: v.code, formula, formatted: v.code };
    const type = v === null ? 'empty' : typeof v === 'number' ? 'number' : typeof v === 'boolean' ? 'boolean' : 'string';
    return { ref: r, type, value: v, formula, formatted: formatValue(v, raw.fmt) };
  }

  getCells(sheet: string, range: string): CellData[][] {
    const r = parseRange(range);
    if (!r) throw new Error(`Bad range "${range}"`);
    const out: CellData[][] = [];
    for (let row = r.start.row; row <= r.end.row; row++) {
      const line: CellData[] = [];
      for (let col = r.start.col; col <= r.end.col; col++) line.push(this.getCell(sheet, cellToRef({ row, col })));
      out.push(line);
    }
    return out;
  }

  setCell(sheet: string, ref: string, input: string): SetCellResult {
    const s = this.canonicalSheet(sheet);
    const r = ref.replace(/\$/g, '').toUpperCase();
    if (!parseCell(r)) throw new Error(`Bad cell "${ref}"`);
    const data = this.sheetOf(s);
    const before = new Map(this.values);
    if (input === '') data.delete(r);
    else {
      let v = input;
      // Typed percentages become fractions, like Excel.
      if (/^-?\d+(\.\d+)?%$/.test(v.trim())) v = String(parseFloat(v) / 100);
      data.set(r, { input: v, fmt: data.get(r)?.fmt });
    }
    this.recalc();
    const changed: CellAddress[] = [];
    const keys = new Set([...before.keys(), ...this.values.keys()]);
    for (const k of keys) {
      const a = before.get(k);
      const b = this.values.get(k);
      const same = a instanceof XlError && b instanceof XlError ? a.code === b.code : a === b;
      if (!same || k === `${s}!${r}`) {
        const { sheet: sh, rest } = splitSheet(k);
        changed.push({ sheet: sh!, ref: rest });
      }
    }
    return { changed };
  }

  recalc(): void {
    this.values.clear();
    const visiting = new Set<string>();
    const compute = (sheet: string, ref: string): Scalar => {
      const key = `${sheet}!${ref}`;
      if (this.values.has(key)) return this.values.get(key)!;
      const raw = this.sheets.get(sheet)?.get(ref);
      let v: Scalar = null;
      if (raw) {
        if (raw.input.startsWith('=')) {
          if (visiting.has(key)) return new XlError('#REF!');
          visiting.add(key);
          try {
            const node = parseFormula(raw.input);
            const out = evaluate(node, {
              sheet,
              range: (sh, rg) => {
                const cs = this.sheets.has(sh) ? sh : [...this.sheets.keys()].find((k) => k.toLowerCase() === sh.toLowerCase());
                const rr = parseRange(rg);
                if (!cs || !rr) return [[new XlError('#REF!')]];
                const grid: Scalar[][] = [];
                for (let row = rr.start.row; row <= rr.end.row; row++) {
                  const line: Scalar[] = [];
                  for (let col = rr.start.col; col <= rr.end.col; col++) line.push(compute(cs, cellToRef({ row, col })));
                  grid.push(line);
                }
                return grid;
              },
              name: (n) => this.resolveName(n),
              udf: (n) => this.udfs.get(n.toUpperCase()),
            });
            v = Array.isArray(out) ? (out[0]?.[0] ?? null) : out;
          } catch (e) {
            v = e instanceof XlError ? e : new XlError('#VALUE!');
          }
          visiting.delete(key);
        } else {
          const n = Number(raw.input);
          v = raw.input.trim() !== '' && Number.isFinite(n) ? n : /^(TRUE|FALSE)$/i.test(raw.input) ? raw.input.toUpperCase() === 'TRUE' : raw.input;
        }
      }
      if (typeof v === 'number' && !Number.isFinite(v)) v = new XlError('#NUM!');
      this.values.set(key, v);
      return v;
    };
    for (const [name, data] of this.sheets) for (const ref of data.keys()) compute(name, ref);
  }

  private resolveName(n: string): { sheet: string; range: string } | null {
    const d = NAMES.find((x) => x.name.toLowerCase() === n.toLowerCase());
    if (!d) return null;
    const { sheet, rest } = splitSheet(d.refersTo);
    return { sheet: sheet!, range: rest.replace(/\$/g, '') };
  }

  private directPrecedents(sheet: string, ref: string): CellAddress[] {
    const raw = this.sheets.get(sheet)?.get(ref);
    if (!raw || !raw.input.startsWith('=')) return [];
    const out: CellAddress[] = [];
    const add = (sh: string, rg: string) => {
      const r = parseRange(rg);
      if (!r) return;
      for (const p of eachCell(r)) out.push({ sheet: this.canonicalSheetSafe(sh), ref: cellToRef(p) });
    };
    for (const r of extractRefs(raw.input, sheet)) add(r.sheet!, r.range);
    for (const t of tokenize(raw.input)) {
      if (t.type === 'name') {
        const n = this.resolveName(t.text);
        if (n) add(n.sheet, n.range);
      }
    }
    return out;
  }
  private canonicalSheetSafe(s: string): string {
    try {
      return this.canonicalSheet(s);
    } catch {
      return s;
    }
  }

  precedents(sheet: string, ref: string, depth = 1): CellAddress[] {
    const s = this.canonicalSheet(sheet);
    const seen = new Set<string>();
    const out: CellAddress[] = [];
    let frontier: CellAddress[] = [{ sheet: s, ref: ref.replace(/\$/g, '').toUpperCase() }];
    for (let d = 0; d < depth && frontier.length; d++) {
      const next: CellAddress[] = [];
      for (const a of frontier)
        for (const p of this.directPrecedents(a.sheet, a.ref)) {
          const k = `${p.sheet}!${p.ref}`;
          if (seen.has(k)) continue;
          seen.add(k);
          out.push(p);
          next.push(p);
        }
      frontier = next;
    }
    return out;
  }

  dependents(sheet: string, ref: string, depth = 1): CellAddress[] {
    const s = this.canonicalSheet(sheet);
    const rev = new Map<string, CellAddress[]>();
    for (const [name, data] of this.sheets)
      for (const r of data.keys())
        for (const p of this.directPrecedents(name, r)) {
          const k = `${p.sheet}!${p.ref}`;
          if (!rev.has(k)) rev.set(k, []);
          rev.get(k)!.push({ sheet: name, ref: r });
        }
    const seen = new Set<string>();
    const out: CellAddress[] = [];
    let frontier: CellAddress[] = [{ sheet: s, ref: ref.replace(/\$/g, '').toUpperCase() }];
    for (let d = 0; d < depth && frontier.length; d++) {
      const next: CellAddress[] = [];
      for (const a of frontier)
        for (const p of rev.get(`${a.sheet}!${a.ref}`) ?? []) {
          const k = `${p.sheet}!${p.ref}`;
          if (seen.has(k)) continue;
          seen.add(k);
          out.push(p);
          next.push(p);
        }
      frontier = next;
    }
    return out;
  }

  definedNames(): DefinedName[] {
    return NAMES.map((n) => ({ ...n }));
  }

  parityReport(): ParityReport {
    const counts: Record<ParityStatus, number> = { match: 0, mismatch: 0, 'no-cache': 0, volatile: 0, 'unsupported-fn': 0, 'external-link': 0 };
    const issues: ParityIssue[] = [];
    const unsupported = new Set<string>();
    let total = 0;
    for (const [sheet, data] of this.sheets)
      for (const [ref, raw] of data) {
        if (!raw.input.startsWith('=')) continue;
        total++;
        const key = `${sheet}!${ref}`;
        const c = this.getCell(sheet, ref);
        const cached = this.cached.get(key) ?? null;
        const fns = tokenize(raw.input)
          .filter((t) => t.type === 'func')
          .map((t) => t.text.toUpperCase())
          .filter((f) => !SUPPORTED_FUNCTIONS.has(f) && !this.udfs.has(f));
        let status: ParityStatus = 'match';
        if (fns.length) {
          status = 'unsupported-fn';
          fns.forEach((f) => unsupported.add(f));
        } else if (isVolatileFormula(raw.input)) status = 'volatile';
        else if (typeof cached === 'number' && typeof c.value === 'number' ? Math.abs(cached - c.value) > 1e-9 : cached !== c.value)
          status = 'mismatch';
        counts[status]++;
        if (status !== 'match')
          issues.push({
            sheet,
            ref,
            status,
            formula: raw.input,
            cached,
            computed: c.value,
            detail: status === 'unsupported-fn' ? `Unsupported: ${fns.join(', ')}` : status === 'volatile' ? 'Recomputes on every recalc' : undefined,
          });
      }
    return { totalFormulaCells: total, counts, issues, unsupportedFunctions: [...unsupported] };
  }

  vbaInventory(): VbaModule[] {
    return [
      {
        name: 'Module1',
        kind: 'standard',
        source: VBA_SOURCE,
        procedures: [
          { name: 'AnnualizedVol', kind: 'function', classification: 'udf', reasons: ['Called from worksheet formulas'], usedIn: [{ sheet: 'Summary', ref: 'B9' }] },
          { name: 'RefreshPrices', kind: 'sub', classification: 'external', reasons: ['calls CreateObject("MSXML2.XMLHTTP")', 'network access'], usedIn: [] },
        ],
      },
    ];
  }

  registerUdf(name: string, impl: UdfImplementation): void {
    this.udfs.set(name.toUpperCase(), impl);
    this.recalc();
  }

  exportPython(): string {
    const lines = ['# Generated by fake calc core', 'cells = {}'];
    for (const [sheet, data] of this.sheets)
      for (const [ref, raw] of data) lines.push(`cells[${JSON.stringify(`${sheet}!${ref}`)}] = ${JSON.stringify(raw.input)}`);
    return lines.join('\n');
  }

  saveAs(path: string): void {
    const obj: Record<string, Record<string, string>> = {};
    for (const [sheet, data] of this.sheets) obj[sheet] = Object.fromEntries([...data].map(([k, v]) => [k, v.input]));
    writeFileSync(path, JSON.stringify(obj, null, 2));
  }

  close(): void {}

  /** For diagnostics only. */
  get fileName(): string {
    return basename(this.path);
  }
}

export function createFakeCore(): CalcCore {
  return {
    async loadWorkbook(path: string) {
      return new FakeWorkbook(path);
    },
  };
}
