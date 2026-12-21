import { randomUUID } from 'node:crypto';
import { accessSync, constants as fsConstants, mkdtempSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join } from 'node:path';
import { unzipSync } from 'fflate';
import type {
  LoadOptions as CoreLoadOptions, LoadProgress,
  CellAddress, CellData, CellState, CellValue, DefinedName, FormattingIssue, OpsResult, ParityIssue, ParityReport, ParityStatus,
  CellStyle, RangeStyles, SaveLoss, SavePreview, SaveVerification, SetCellResult, SheetInfo, SheetLayout, StylePatch, UdfImplementation, UnsupportedSheet,
  VbaModule, Workbook, WorkbookOp, WorkbookProvenance, WorkbookSnapshot, WorkbookStyles,
} from './contract.js';
import { canonicalFormula, formulaMentionsSheet, renameSheetInFormula } from './edit/formulaText.js';
import { mergePatch, normalisePatch, normaliseSide, toEnginePatch } from './edit/stylePatch.js';
import { readXlsxBytes, readXlsxFiles } from './xlsx/reader.js';
import { colWidthToPx, ptToPx } from './xlsx/styles.js';
import { FEATURES, packageFeatures, packageProblems, type FeatureCount } from './xlsx/package.js';
import { patchSavedPackage, type SavePatch } from './xlsx/savepatch.js';
import type { Engine, EngineFactory, EngineValue } from './engine/engine.js';
import { ALWAYS_UNSUPPORTED, functionsSupported } from './engine/support.js';
import { analyzeFormula, findName, tableDefFromRaw, type AnalysisContext, type NameDef } from './formula/analyze.js';
import { parseFormula, type Node } from './formula/parser.js';
import { compileShift, prefixText, tokenize } from './formula/tokenizer.js';
import { compareKeys, DepGraph, feedbackCells } from './graph/depgraph.js';
import { ColumnIndex, Coverage, lowerBound, SegTree } from './graph/ranges.js';
import { childrenOf, normaliseDialect } from './formula/rewrite.js';
import { cellKey, colToNum, formatArea, formatCell, MAX_COL, MAX_ROW, parseArea, parseCell, parseKey, quoteSheet, type Area } from './refs.js';
import { displayFormula, engineToCellValue, sameEngineValue, valuesMatch, valuesNearMatch } from './values.js';
import { formatValue, sameFormatCategory } from './format.js';
import { type RawCell, type RawSheet, type RawWorkbook } from './xlsx/reader.js';
import { StyleModel } from './styles/model.js';
import type { CfHost } from './styles/conditional.js';
import { vbaInventoryFromProject } from './vba/inventory.js';
import { exportPythonScript } from './python/export.js';

const SCRATCH_SHEET = '__calccore_udf';
const ITER_SHEET = '__calccore_iter';
const CF_SHEET = '__calccore_cf';
/** Upper bound on host fixpoint rounds (UDF propagation + iterative calculation). */
const MAX_HOST_ROUNDS = 2000;
const ERROR_LITERAL = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|GETTING_DATA)$/;
const SHEET_KIND_LABEL: Record<UnsupportedSheet['kind'], string> = {
  macrosheet: 'Excel 4 (XLM) macro sheet',
  dialogsheet: 'Excel 5 dialog sheet',
  chartsheet: 'chart sheet',
};
const DATE_FUNCTIONS = new Set(['YEAR', 'MONTH', 'DAY', 'DATE', 'TEXT', 'EOMONTH', 'EDATE', 'WEEKDAY', 'WEEKNUM', 'ISOWEEKNUM', 'DATEVALUE', 'NETWORKDAYS', 'NETWORKDAYS.INTL', 'WORKDAY', 'WORKDAY.INTL', 'YEARFRAC', 'DATEDIF', 'DAYS360', 'TODAY', 'NOW']);

interface IterCut {
  key: string;
  /** row in the iteration scratch sheet holding the cut cell's formula */
  row: number;
  value: CellValue;
}

interface UdfArg {
  kind: 'area' | 'expr' | 'missing';
  sheet?: number;
  area?: Area;
  /** scratch column holding the argument expression, for kind 'expr' */
  col?: number;
}
interface UdfSlot {
  name: string;
  row: number;
  args: UdfArg[];
  last?: CellValue | CellValue[][] | undefined;
  lastSet: boolean;
}

export interface LoadOptions {
  factory: EngineFactory;
}

/** Defined name as the host tracks it (scope: engine sheet index; -1 for a sheet that is not loaded). */
type HostName = NameDef & { foreignScope?: string };

/** In-app geometry changes of a sheet (written to the engine as well; merges only at save). */
interface LayoutOverride {
  /** column → width in Excel characters */
  cols: Map<number, number>;
  /** row → height in points */
  rows: Map<number, number>;
  /** the sheet's complete merge list once changed in the app */
  merges?: string[];
  frozen?: [number, number];
}

interface WorkbookOptions {
  isNew?: boolean;
  /** Package features of the file as read (for save previews). */
  features?: Map<string, FeatureCount>;
  restore?: { host: HostState; udfs: Map<string, UdfImplementation> };
}

/** Host-side state that is not in the engine (see snapshot()). */
interface HostState {
  sheets: string[];
  rawIdx: number[];
  formulas: Array<[string, string]>;
  arrayChildren: string[];
  arrayMasterOf: Array<[string, string]>;
  arrayRanges: Array<[string, Area]>;
  dynamicMasters: string[];
  opaque: Array<[string, string]>;
  populated: Array<[number, string[]]>;
  names: HostName[];
  tables: AnalysisContext['tables'];
  cutMemory: Array<[string, CellValue]>;
  edited: boolean;
  stylePatches: Array<[number, Array<[string, StylePatch]>]>;
  layout: Array<[number, { cols: Array<[number, number]>; rows: Array<[number, number]>; merges?: string[]; frozen?: [number, number] }]>;
  values: Array<[string, EngineValue]>;
}

const MAX_OP_CELLS = 200_000;
const SHEET_NAME_BAD = /[\/?*[\]:]/;

export class WorkbookImpl implements Workbook {
  readonly id = randomUUID();
  private sheetNamesList: string[];
  private formulas = new Map<string, string>();
  /** Non-master cells covered by array formulas (values come from the master). */
  private arrayChildren = new Set<string>();
  /** Array formula cells (masters and children) -> master key. */
  private arrayMasterOf = new Map<string, string>();
  /** Array formula masters -> the range the file records for them. */
  private arrayRanges = new Map<string, Area>();
  /** Dynamic-array masters (their spill can grow past the recorded range). */
  private dynamicMasters = new Set<string>();
  /** Formula cells the host cannot hand to the engine (e.g. shared formula without its master). */
  private opaqueFormulas = new Map<string, string>();
  /** Sheets in the file that are not loaded into the engine (macro, dialog, chart sheets). */
  private notLoaded: UnsupportedSheet[] = [];
  /** Lower-cased names of notLoaded sheets -> kind. */
  private notLoadedKinds = new Map<string, UnsupportedSheet['kind']>();
  /** Set when a circular reference runs through an array formula (the host cannot cut it). */
  private iterBlocked: string | null = null;
  private graph: DepGraph;
  private lastValues = new Map<string, EngineValue>();
  private populated = new Map<number, Set<string>>();
  /** Sorted per-column index of populated cells, per sheet (dropped when the sheet's populated set changes). */
  private populatedIndex = new Map<number, ColumnIndex>();
  private udfs = new Map<string, UdfImplementation>();
  private udfCells = new Map<string, { original: string; rewritten: string }>();
  private slots: UdfSlot[] = [];
  private scratchSheet = -1;
  private iterSheet = -1;
  private cuts: IterCut[] = [];
  /** Last converged values of iteration cut cells, used to seed the next setup. */
  private cutMemory = new Map<string, CellValue>();
  private iterState: { converged: boolean; rounds: number } = { converged: true, rounds: 0 };
  private edited = false;
  private closed = false;
  private vbaCache: VbaModule[] | null = null;
  /** Formatting model, built on first use (styles, layouts, conditional formats). */
  private styleModel: StyleModel | null = null;
  /** Hidden sheet holding one formula per (conditional-format rule, cell). */
  private cfSheet = -1;
  private cfAlloc = { col: 1, row: 1 };
  /** Increases on every recalculation (conditional-format statistics are cached per epoch). */
  private calcEpoch = 0;
  readonly ctx: AnalysisContext;
  /** Raw sheet (from the file) behind each loaded sheet, by engine index; null for sheets added in the app. */
  private rawOf: (RawSheet | null)[] = [];
  /** In-app formatting per sheet: "row:col" → the cell's accumulated patch. */
  private stylePatches = new Map<number, Map<string, StylePatch>>();
  private layoutOv = new Map<number, LayoutOverride>();
  /** Created in the app with CalcCore.newWorkbook: no file, no saved values. */
  readonly isNew: boolean;
  private features: Map<string, FeatureCount>;

  constructor(readonly path: string, readonly raw: RawWorkbook, private engine: Engine, private factory: EngineFactory, opts: WorkbookOptions = {}) {
    this.isNew = opts.isNew ?? false;
    this.features = opts.features ?? new Map();
    if (opts.restore) {
      this.sheetNamesList = [];
      this.ctx = { sheetNames: this.sheetNamesList, names: [], tables: [] };
      this.graph = new DepGraph(this.ctx);
      for (const rs of raw.sheets) {
        if (rs.kind === 'worksheet') continue;
        this.notLoaded.push(notLoadedOf(rs));
        this.notLoadedKinds.set(rs.name.toLowerCase(), rs.kind as UnsupportedSheet['kind']);
      }
      for (const [n, impl] of opts.restore.udfs) this.udfs.set(n, impl);
      this.loadHost(opts.restore.host);
      this.rebuildShims();
      this.recalcInternal();
      return;
    }
    this.sheetNamesList = engine.sheetNames();
    const engineIndexOfRaw = (rawIdx: number | null): number | null => {
      if (rawIdx === null) return null;
      const s = raw.sheets[rawIdx];
      return s ? this.sheetIndex(s.name) : -1;
    };
    const names: HostName[] = raw.definedNames.map((d) => {
      const scope = engineIndexOfRaw(d.localSheetId);
      const n: HostName = { name: d.name, refersTo: d.refersTo, scope };
      if (scope === -1) n.foreignScope = raw.sheets[d.localSheetId!]?.name ?? String(d.localSheetId);
      return n;
    });
    const tables = raw.tables.map((t) => tableDefFromRaw(t, this.sheetIndex(t.sheet))).filter((t) => t.sheet >= 0);
    this.ctx = { sheetNames: this.sheetNamesList, names, tables };
    this.graph = new DepGraph(this.ctx);
    this.rawOf = this.sheetNamesList.map(() => null);
    for (const rs of raw.sheets) {
      if (rs.kind !== 'worksheet') {
        // Never evaluate macro/dialog sheet content as worksheet formulas, even if the engine lists the sheet.
        this.notLoaded.push(notLoadedOf(rs));
        this.notLoadedKinds.set(rs.name.toLowerCase(), rs.kind);
        continue;
      }
      const si = this.sheetIndex(rs.name);
      if (si < 0) continue;
      this.rawOf[si] = rs;
      const pop = this.populatedSet(si);
      for (const [rc, c] of rs.cells) {
        const key = cellKey(si, c.row, c.col);
        // rc is the reader's own "row:col" key: the same string, not a second copy.
        if (c.cached !== undefined || c.formula) pop.add(rc);
        if (c.inArrayOf && c.formulaKind !== 'dataTable') {
          // An array formula's other cells depend on the top-left (master) cell, which
          // computes the whole array: record that edge so dependents/parity/export see it.
          const m = parseCell(c.inArrayOf);
          const mk = cellKey(si, m.row, m.col);
          this.arrayChildren.add(key);
          this.arrayMasterOf.set(key, mk);
          this.graph.setFormula(si, c.row, c.col, formatCell(m.row, m.col));
          continue;
        }
        if (c.orphanShared && !c.formula) {
          this.opaqueFormulas.set(key, 'shared formula whose defining (master) cell is missing from the file; it cannot be reconstructed');
          continue;
        }
        if (c.formulaKind === 'array' && c.formula && c.formulaRef) {
          const key0 = key;
          this.arrayMasterOf.set(key0, key0);
          this.arrayRanges.set(key0, parseArea(c.formulaRef));
          if (c.dynamicArray) this.dynamicMasters.add(key0);
        }
        if (c.formula) {
          const f = c.formulaKind === 'dataTable' ? c.formula : normaliseDialect(c.formula);
          this.formulas.set(key, f);
          this.graph.setFormula(si, c.row, c.col, f);
          if (f !== c.formula) engine.setFormula(si, c.row, c.col, '=' + f);
        }
      }
    }
    this.setupIteration();
    this.recalcInternal();
  }

  /** load() in steps, reporting each one and yielding to the event loop so the report can be delivered. */
  static async loadAsync(path: string, factory: EngineFactory, opts: CoreLoadOptions): Promise<WorkbookImpl> {
    const steps = 4;
    const step = async (phase: LoadProgress['phase'], n: number) => {
      opts.onProgress?.({ phase, step: n, steps });
      await new Promise<void>((r) => setImmediate(r));
    };
    await step('unzip', 1);
    let files: Record<string, Uint8Array> | null;
    try {
      files = unzipSync(new Uint8Array(readFileSync(path)));
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code) throw e;
      throw new Error(`${path} is not a valid xlsx/xlsm (zip) file: ${(e as Error).message}`);
    }
    await step('read', 2);
    const raw = readXlsxFiles(files, path);
    let features: Map<string, FeatureCount> = new Map();
    try {
      features = packageFeatures(files);
    } catch {
      /* the reader already accepted the package; features stay unknown */
    }
    files = null; // the decompressed parts are not needed past this point
    await step('engine', 3);
    const engine = factory.fromXlsx(path);
    await step('calculate', 4);
    return new WorkbookImpl(path, raw, engine, factory, { features });
  }

  static load(path: string, factory: EngineFactory, opts: { isNew?: boolean } = {}): WorkbookImpl {
    let files: Record<string, Uint8Array>;
    try {
      files = unzipSync(new Uint8Array(readFileSync(path)));
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code) throw e;
      throw new Error(`${path} is not a valid xlsx/xlsm (zip) file: ${(e as Error).message}`);
    }
    // Unzipped once: the reader and the feature scan share the parts.
    const raw = readXlsxFiles(files, path);
    let features: Map<string, FeatureCount> = new Map();
    try {
      features = packageFeatures(files);
    } catch {
      /* the reader already accepted the package; features stay unknown */
    }
    const engine = factory.fromXlsx(path);
    return new WorkbookImpl(path, raw, engine, factory, { ...opts, features });
  }

  // ---------------------------------------------------------------- helpers
  private check() {
    if (this.closed) throw new Error('Workbook is closed');
  }
  private sheetIndex(name: string): number {
    const lower = name.toLowerCase();
    return this.sheetNamesList.findIndex((n) => n.toLowerCase() === lower);
  }
  private requireSheet(name: string): number {
    const i = this.sheetIndex(name);
    if (i < 0) throw new Error(`Unknown sheet "${name}"`);
    return i;
  }
  private populatedSet(sheet: number): Set<string> {
    let s = this.populated.get(sheet);
    if (!s) this.populated.set(sheet, (s = new Set()));
    this.populatedIndex.delete(sheet);
    return s;
  }
  private populatedCells(sheet: number): ColumnIndex | null {
    const pop = this.populated.get(sheet);
    if (!pop?.size) return null;
    let idx = this.populatedIndex.get(sheet);
    if (!idx) {
      const cells: Array<[number, number]> = [];
      for (const rc of pop) {
        const i = rc.indexOf(':');
        cells.push([Number(rc.slice(0, i)), Number(rc.slice(i + 1))]);
      }
      this.populatedIndex.set(sheet, (idx = new ColumnIndex(cells)));
    }
    return idx;
  }
  private addr(key: string): CellAddress {
    const [s, r, c] = parseKey(key);
    return { sheet: this.sheetNamesList[s]!, ref: formatCell(r, c) };
  }
  private rawCellFor(key: string): RawCell | undefined {
    const [s, r, c] = parseKey(key);
    return this.rawOf[s]?.cells.get(`${r}:${c}`);
  }
  private trackedKeys(): string[] {
    return [...this.formulas.keys(), ...this.arrayChildren];
  }
  private takeSnapshot(): Map<string, string> {
    const changed = new Map<string, string>();
    for (const key of this.trackedKeys()) {
      const [s, r, c] = parseKey(key);
      const v = this.engine.getValue(s, r, c);
      if (!sameEngineValue(this.lastValues.get(key), v)) changed.set(key, key);
      this.lastValues.set(key, v);
    }
    return changed;
  }

  private recalcInternal(): Map<string, string> {
    this.calcEpoch++;
    this.engine.evaluate();
    let rounds = 0;
    let converged = true;
    if (this.slots.length || this.cuts.length) {
      converged = false;
      for (; rounds < MAX_HOST_ROUNDS; rounds++) {
        const a = this.udfPass();
        const b = this.iterPass();
        if (!a && !b) { converged = true; break; }
        this.engine.evaluate();
      }
    }
    this.iterState = { converged, rounds };
    return this.takeSnapshot();
  }

  /** Engine-side formula of a cell (after UDF rewriting), without "=". */
  private engineFormulaOf(key: string): string | undefined {
    return this.udfCells.get(key)?.rewritten ?? this.formulas.get(key);
  }

  // ---------------------------------------------------------------- iterative calculation shim
  /**
   * Excel workbooks saved with iterative calculation (calcPr iterate=1) may contain
   * circular references. The engine has no iterative mode, so the host breaks each
   * cycle at a small set of "cut" cells: the cut cell holds a constant in the engine,
   * its real formula is evaluated in a hidden scratch sheet, and the host feeds the
   * result back until nothing changes (Jacobi fixpoint iteration).
   */
  private setupIteration() {
    if (!this.raw.calc.iterate) return;
    const { cyclic } = this.graph.topoOrder();
    if (!cyclic.size) return;
    const cycleEdges = new Map<string, string[]>();
    for (const k of cyclic) cycleEdges.set(k, this.graph.formulaPrecedents(k).filter((p) => cyclic.has(p)));
    const cutKeys = feedbackCells(cyclic, (k) => cycleEdges.get(k) ?? []);
    const arrayCut = cutKeys.find((k) => this.arrayMasterOf.has(k));
    if (arrayCut) {
      // The engine cannot hold a constant inside an array formula, so this cycle is left to the
      // engine (and reported as a mismatch) rather than iterated from a wrong starting point.
      this.iterBlocked = `${this.addr(arrayCut).sheet}!${this.addr(arrayCut).ref}`;
      return;
    }
    this.iterBlocked = null;
    if (this.iterSheet < 0) {
      this.iterSheet = this.engine.addSheet(ITER_SHEET);
      this.engine.hideSheet(this.iterSheet);
    }
    this.cuts = cutKeys.map((key, i) => {
      const [s, r, c] = parseKey(key);
      const f = this.engineFormulaOf(key)!;
      this.engine.setFormula(this.iterSheet, i + 1, 1, '=' + this.absolutize(f, s, r, c));
      // Seed: last converged value after edits; 0 on first load (never Excel's cached value).
      const seed = this.cutMemory.get(key) ?? 0;
      this.writeValue(s, r, c, seed);
      return { key, row: i + 1, value: seed };
    });
  }

  private teardownIteration() {
    for (const cut of this.cuts) {
      const [s, r, c] = parseKey(cut.key);
      this.cutMemory.set(cut.key, cut.value);
      const f = this.engineFormulaOf(cut.key);
      if (f !== undefined) this.engine.setFormula(s, r, c, '=' + f);
      this.engine.clear(this.iterSheet, cut.row, 1);
    }
    this.cuts = [];
  }

  private iterPass(): boolean {
    let changed = false;
    for (const cut of this.cuts) {
      const v = engineToCellValue(this.engine.getValue(this.iterSheet, cut.row, 1));
      const same = typeof v === 'number' && typeof cut.value === 'number' ? v === cut.value || Math.abs(v - cut.value) <= 1e-15 * Math.abs(v) : v === cut.value;
      if (same) continue;
      cut.value = v;
      const [s, r, c] = parseKey(cut.key);
      this.writeValue(s, r, c, v);
      changed = true;
    }
    return changed;
  }

  /** Write a computed value into a cell as a constant. */
  private writeValue(s: number, r: number, c: number, v: CellValue) {
    if (v === null || v === undefined) this.engine.clear(s, r, c);
    else if (typeof v === 'number') {
      if (Number.isFinite(v)) this.engine.setNumber(s, r, c, v);
      else this.engine.setFormula(s, r, c, '=#NUM!');
    } else if (typeof v === 'boolean') this.engine.setBoolean(s, r, c, v);
    else if (/^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!)$/.test(v)) this.engine.setFormula(s, r, c, '=' + (v === '#N/A' ? 'NA()' : v));
    else if (/^#(ERROR|CIRC|N\/IMPL)!?/.test(v)) this.engine.setFormula(s, r, c, '=#VALUE!');
    else this.engine.setText(s, r, c, v);
  }

  /** Re-derive UDF rewrites and iteration cuts after formulas or UDF registrations change. */
  private rebuildShims() {
    this.teardownIteration();
    this.rebuildUdfs();
    this.setupIteration();
  }

  /** Internal: state of the last host fixpoint (UDF + iterative calculation). */
  hostIterationState() {
    return { ...this.iterState, cutCells: this.cuts.map((c) => this.addr(c.key)) };
  }

  // ---------------------------------------------------------------- Workbook API
  getSheets(): SheetInfo[] {
    this.check();
    const loaded = this.sheetNamesList.length;
    const counts = new Array<number>(loaded).fill(0);
    for (const k of this.formulas.keys()) {
      // sheet index = the digits before the first ":" of the key
      let sh = 0;
      for (let i = 0, ch: number; (ch = k.charCodeAt(i)) !== 58; i++) sh = sh * 10 + (ch - 48);
      if (sh < loaded) counts[sh]!++;
    }
    // Used range = bounding box of the cells that hold a value or a formula. The box of
    // every cell the engine stores is found without asking the engine about any cell; it is
    // the answer whenever each of its four edges carries a real cell. Only a sheet whose
    // edge consists of formatted-but-empty cells is examined cell by cell.
    type Box = { minRow: number; maxRow: number; minCol: number; maxCol: number };
    const all = this.engine.allCells();
    const box: (Box | undefined)[] = new Array(loaded);
    for (const [s, r, c] of all) {
      // Helper sheets (UDF, iteration, conditional-format scratch) come after the workbook's own.
      if (s >= loaded) continue;
      const d = box[s];
      if (!d) box[s] = { minRow: r, maxRow: r, minCol: c, maxCol: c };
      else {
        if (r < d.minRow) d.minRow = r;
        if (r > d.maxRow) d.maxRow = r;
        if (c < d.minCol) d.minCol = c;
        if (c > d.maxCol) d.maxCol = c;
      }
    }
    const real = (s: number, r: number, c: number) => this.engine.getValue(s, r, c).type !== 'empty' || !!this.engine.getFormula(s, r, c);
    // bit 1 top edge, 2 bottom, 4 left, 8 right
    const edges = new Uint8Array(loaded);
    for (const [s, r, c] of all) {
      if (s >= loaded || edges[s] === 15) continue;
      const d = box[s]!;
      const on = (r === d.minRow ? 1 : 0) | (r === d.maxRow ? 2 : 0) | (c === d.minCol ? 4 : 0) | (c === d.maxCol ? 8 : 0);
      if ((on & ~edges[s]!) !== 0 && real(s, r, c)) edges[s]! |= on;
    }
    const dims = new Map<number, Box>();
    const slow = new Set<number>();
    for (let s = 0; s < loaded; s++) {
      if (!box[s]) continue;
      if (edges[s] === 15) dims.set(s, box[s]!);
      else slow.add(s);
    }
    if (slow.size) {
      for (const [s, r, c] of all) {
        if (!slow.has(s) || !real(s, r, c)) continue;
        const d = dims.get(s);
        if (!d) dims.set(s, { minRow: r, maxRow: r, minCol: c, maxCol: c });
        else {
          d.minRow = Math.min(d.minRow, r); d.maxRow = Math.max(d.maxRow, r);
          d.minCol = Math.min(d.minCol, c); d.maxCol = Math.max(d.maxCol, c);
        }
      }
    }
    return this.sheetNamesList.map((name, index) => {
      const d = dims.get(index);
      return {
        name,
        index,
        usedRange: d ? formatArea({ r1: d.minRow, c1: d.minCol, r2: d.maxRow, c2: d.maxCol }) : null,
        rowCount: d ? d.maxRow : 0,
        columnCount: d ? d.maxCol : 0,
        formulaCount: counts[index] ?? 0,
      };
    });
  }

  getCell(sheet: string, ref: string): CellData {
    this.check();
    const s = this.requireSheet(sheet);
    const { row, col } = parseCell(ref);
    return this.cellData(s, row, col);
  }

  private cellData(s: number, row: number, col: number): CellData {
    const v = this.engine.getValue(s, row, col);
    const key = cellKey(s, row, col);
    const f = this.formulas.get(key);
    let formatted = '';
    let fallback = false;
    let color: string | undefined;
    if (v.type !== 'empty') {
      if (this.engine.getNumberFormat) {
        const r = formatValue(v, this.engine.getNumberFormat(s, row, col), this.raw.date1904);
        formatted = r.text;
        fallback = r.fallback;
        color = r.color;
      } else formatted = this.engine.getFormatted(s, row, col);
    }
    const data: CellData = { ref: formatCell(row, col), type: v.type, value: engineToCellValue(v), formatted };
    if (fallback) data.formatFallback = true;
    if (color) data.formatColor = color;
    if (f !== undefined) data.formula = displayFormula(f);
    const master = this.arrayMasterOf.get(key);
    const area = master !== undefined ? this.arrayRanges.get(master) : undefined;
    if (area && (area.r1 !== area.r2 || area.c1 !== area.c2 || master !== key)) data.arrayRange = formatArea(area);
    return data;
  }

  getCells(sheet: string, range: string): CellData[][] {
    this.check();
    const s = this.requireSheet(sheet);
    const a = parseArea(range);
    const cells = (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1);
    if (cells > 2_000_000) throw new Error(`Range ${range} is too large (${cells} cells)`);
    const out: CellData[][] = [];
    for (let r = a.r1; r <= a.r2; r++) {
      const row: CellData[] = [];
      for (let c = a.c1; c <= a.c2; c++) row.push(this.cellData(s, r, c));
      out.push(row);
    }
    return out;
  }

  setCell(sheet: string, ref: string, input: string): SetCellResult {
    this.check();
    const s = this.requireSheet(sheet);
    const { row, col } = parseCell(ref);
    if (input.startsWith('=') && input.length > 1) return this.applyEdit(s, row, col, { kind: 'formula', formula: input });
    if (input === '') return this.applyEdit(s, row, col, { kind: 'empty' });
    return this.applyEdit(s, row, col, { kind: 'input', input });
  }

  /** Exact content of a cell (formula as stored, or typed literal), for undo. */
  getCellState(sheet: string, ref: string): CellState {
    this.check();
    const s = this.requireSheet(sheet);
    const { row, col } = parseCell(ref);
    const key = cellKey(s, row, col);
    const fmt = this.engine.getNumberFormat?.(s, row, col) ?? null;
    const withFmt = (st: CellState): CellState => (fmt !== null ? { ...st, numberFormat: fmt } : st);
    const f = this.formulas.get(key);
    if (f !== undefined) return withFmt({ kind: 'formula', formula: '=' + f });
    const opaque = this.opaqueFormulas.get(key);
    if (opaque !== undefined) throw new Error(`${sheet}!${ref}: ${opaque}`);
    const v = this.engine.getValue(s, row, col);
    switch (v.type) {
      case 'empty': return withFmt({ kind: 'empty' });
      case 'number': return withFmt({ kind: 'number', value: v.value as number });
      case 'string': return withFmt({ kind: 'string', value: v.value as string });
      case 'boolean': return withFmt({ kind: 'boolean', value: v.value as boolean });
      case 'error': return withFmt({ kind: 'error', value: String(v.value) });
    }
  }

  /** Put back a state captured with getCellState; atomic like setCell. */
  restoreCellState(sheet: string, ref: string, state: CellState): SetCellResult {
    this.check();
    const s = this.requireSheet(sheet);
    const { row, col } = parseCell(ref);
    switch (state.kind) {
      case 'formula':
        if (!state.formula.startsWith('=') || state.formula.length < 2) throw new Error(`Invalid formula state "${state.formula}" (must start with "=")`);
        break;
      case 'number':
        if (typeof state.value !== 'number' || !Number.isFinite(state.value)) throw new Error('Invalid number state');
        break;
      case 'string':
        if (typeof state.value !== 'string') throw new Error('Invalid string state');
        break;
      case 'boolean':
        if (typeof state.value !== 'boolean') throw new Error('Invalid boolean state');
        break;
      case 'error':
        if (!ERROR_LITERAL.test(state.value)) throw new Error(`Invalid error state "${state.value}"`);
        break;
      case 'empty':
        break;
      default:
        throw new Error(`Unknown cell state kind "${(state as { kind: string }).kind}"`);
    }
    if (state.numberFormat !== undefined && typeof state.numberFormat !== 'string') throw new Error('Invalid number format in cell state');
    const { numberFormat, ...content } = state;
    return this.applyEdit(s, row, col, content as CellState, numberFormat);
  }

  /**
   * The one path that changes a cell. The engine is changed first (it is the only step
   * that can fail, e.g. writing into an array formula); host state (formula map,
   * dependency graph, populated cells, UDF and iteration shims) only after it succeeded,
   * so a failed edit leaves the workbook exactly as it was.
   */
  private applyEdit(s: number, row: number, col: number, edit: CellState | { kind: 'input'; input: string }, numberFormat?: string): SetCellResult {
    const key = cellKey(s, row, col);
    const where = `${this.sheetNamesList[s]}!${formatCell(row, col)}`;
    const master = this.arrayMasterOf.get(key);
    if (master !== undefined && master !== key) {
      const area = this.arrayRanges.get(master);
      throw new Error(`${where} is part of the array formula in ${this.addr(master).ref}${area ? ` (${formatArea(area)})` : ''}; edit the array formula in its top-left cell`);
    }
    const area = master !== undefined ? this.arrayRanges.get(master) : undefined;
    const multiCellArray = !!area && (area.r1 !== area.r2 || area.c1 !== area.c2);
    if (multiCellArray && edit.kind !== 'formula') {
      throw new Error(`${where} is the top-left cell of the array formula ${formatArea(area!)}; it can only be given another formula`);
    }
    if (this.opaqueFormulas.has(key)) throw new Error(`${where}: ${this.opaqueFormulas.get(key)}`);
    const isFormula = edit.kind === 'formula';
    const hadUdf = this.udfCells.has(key);
    const hadFormula = this.formulas.has(key);
    const iterating = this.cuts.length > 0 || this.raw.calc.iterate;
    let torn = false;
    if ((iterating && (isFormula || hadFormula)) || this.cuts.some((c) => c.key === key)) {
      this.teardownIteration();
      torn = true;
    }
    const fmtBefore = this.engine.getNumberFormat?.(s, row, col) ?? null;
    try {
      switch (edit.kind) {
        case 'formula':
          // updateCellWithFormula keeps an array formula's range; user input would be refused there.
          if (multiCellArray) this.engine.setFormula(s, row, col, edit.formula);
          else this.engine.setInput(s, row, col, edit.formula);
          break;
        case 'empty': this.engine.clear(s, row, col); break;
        case 'input': this.engine.setInput(s, row, col, edit.input); break;
        case 'number': this.engine.setNumber(s, row, col, edit.value); break;
        case 'string': this.engine.setText(s, row, col, edit.value); break;
        case 'boolean': this.engine.setBoolean(s, row, col, edit.value); break;
        case 'error': this.engine.setInput(s, row, col, edit.value); break;
      }
    } catch (e) {
      if (torn) {
        this.setupIteration();
        this.recalcInternal();
      }
      throw e;
    }
    // Number format: only after the content change succeeded; a failure here leaves the
    // (cosmetic) format as the engine set it rather than half-applying the edit.
    try {
      if (numberFormat !== undefined && this.engine.setNumberFormat) {
        // Undo: put back the number format the cell had when its state was captured.
        if ((this.engine.getNumberFormat?.(s, row, col) ?? null) !== numberFormat) this.engine.setNumberFormat(s, row, col, numberFormat);
      } else if (edit.kind === 'input' && fmtBefore !== null && this.engine.setNumberFormat) {
        // Typing "1%" into a "0.00%" cell: the engine picks "0%"; Excel keeps the cell's own percentage format.
        const fmtAfter = this.engine.getNumberFormat?.(s, row, col) ?? null;
        if (fmtAfter !== fmtBefore && sameFormatCategory(fmtBefore, fmtAfter)) this.engine.setNumberFormat(s, row, col, fmtBefore);
      }
    } catch {
      /* keep the engine's format */
    }
    this.edited = true;
    if (isFormula) {
      const f = edit.formula.slice(1);
      this.formulas.set(key, f);
      this.graph.setFormula(s, row, col, f);
      this.populatedSet(s).add(`${row}:${col}`);
    } else {
      this.formulas.delete(key);
      this.graph.setFormula(s, row, col, null);
      if (edit.kind === 'empty') this.populatedSet(s).delete(`${row}:${col}`);
      else this.populatedSet(s).add(`${row}:${col}`);
    }
    if (hadUdf || this.usesUdf(key)) this.rebuildUdfs();
    if (this.raw.calc.iterate && this.cuts.length === 0) this.setupIteration();
    const changed = this.recalcInternal();
    changed.delete(key);
    const result: CellAddress[] = [this.addr(key)];
    for (const k of [...changed.keys()].sort(compareKeys)) result.push(this.addr(k));
    return { changed: result };
  }

  recalc(): void {
    this.check();
    this.recalcInternal();
  }

  /**
   * Non-empty cells the formula in (sheet,ref) reads, to `depth` levels (default: all levels).
   * Ranges are clipped to populated cells through a sorted per-column index, and each
   * column interval is enumerated once per call (Coverage), so overlapping ranges such
   * as running totals cost O(result) rather than O(sum of range sizes).
   */
  precedents(sheet: string, ref: string, depth = Infinity): CellAddress[] {
    this.check();
    const s = this.requireSheet(sheet);
    const { row, col } = parseCell(ref);
    const start = cellKey(s, row, col);
    const seen = new Set<string>();
    const coverage = new Map<number, Coverage>();
    let frontier = [start];
    let level = 0;
    while (frontier.length && level < depth) {
      level++;
      const next: string[] = [];
      const visit = (p: string) => {
        if (seen.has(p) || p === start) return;
        seen.add(p);
        if (this.graph.has(p)) next.push(p);
      };
      for (const k of frontier) {
        const info = this.graph.info(k);
        if (!info) continue;
        for (const a of info.areas) {
          if (a.r1 === a.r2 && a.c1 === a.c2) {
            if (this.populated.get(a.sheet)?.has(`${a.r1}:${a.c1}`)) visit(cellKey(a.sheet, a.r1, a.c1));
            continue;
          }
          const idx = this.populatedCells(a.sheet);
          if (!idx) continue;
          let cov = coverage.get(a.sheet);
          if (!cov) coverage.set(a.sheet, (cov = new Coverage()));
          const cv = cov;
          idx.forEachRun(a, (c, rows, lo, hi) => {
            cv.takeGaps(c, a.r1, a.r2, (g1, g2) => {
              for (let i = lowerBound(rows, g1, lo, hi); i < hi && rows[i]! <= g2; i++) visit(cellKey(a.sheet, rows[i]!, c));
            });
          });
        }
      }
      frontier = next;
    }
    return [...seen].sort(compareKeys).map((k) => this.addr(k));
  }

  /**
   * Cells whose formulas read (sheet,ref), to `depth` levels (default: all levels).
   * OFFSET/INDIRECT cells are included conservatively because their inputs are not static.
   */
  dependents(sheet: string, ref: string, depth = Infinity): CellAddress[] {
    this.check();
    const s = this.requireSheet(sheet);
    const { row, col } = parseCell(ref);
    const start = cellKey(s, row, col);
    const d = this.graph.dependents([start], depth);
    d.delete(start);
    return [...d.keys()].sort(compareKeys).map((k) => this.addr(k));
  }

  /** Internal: dependents as keys (used by tests/verification). */
  dependentKeys(sheet: number, row: number, col: number): Set<string> {
    return new Set(this.graph.dependents([cellKey(sheet, row, col)]).keys());
  }

  /** Internal: formula cells that are volatile or downstream of a volatile cell. */
  volatileClosure(): Set<string> {
    const vol = [...this.graph.volatileCells];
    const out = new Set(vol);
    for (const k of this.graph.dependents(vol).keys()) out.add(k);
    return out;
  }

  definedNames(): DefinedName[] {
    this.check();
    return (this.ctx.names as HostName[]).map((d) => ({
      name: d.name,
      refersTo: d.refersTo,
      scope: d.scope === null ? null : d.scope >= 0 ? this.sheetNamesList[d.scope] ?? null : d.foreignScope ?? null,
    }));
  }

  // ---------------------------------------------------------------- parity
  parityReport(): ParityReport {
    this.check();
    if (this.isNew) {
      // Created in the app: there are no saved values to check against, so nothing is claimed.
      const counts: Record<ParityStatus, number> = { match: 0, mismatch: 0, 'no-cache': 0, volatile: 0, 'unsupported-fn': 0, 'external-link': 0 };
      return { totalFormulaCells: 0, counts, issues: [], unsupportedFunctions: [], rootCauses: [], nearMatchCount: 0, arrayCells: 0, unsupportedSheets: [], provenance: this.provenance(), basis: 'new' };
    }
    if (this.edited) {
      // Parity is about the file as Excel saved it: verify on a fresh, unedited copy.
      const fresh = new WorkbookImpl(this.path, this.raw, this.factory.fromXlsx(this.path), this.factory);
      try {
        for (const [n, impl] of this.udfs) fresh.registerUdf(n, impl);
        const rep = fresh.parityReport();
        // Sheets renamed in the app since: name them as they are now.
        const now = new Map<string, string>();
        this.rawOf.forEach((rs, i) => {
          if (rs && rs.name !== this.sheetNamesList[i]) now.set(rs.name.toLowerCase(), this.sheetNamesList[i]!);
        });
        if (now.size) {
          const fix = <T extends { sheet: string }>(a: T): T => (now.has(a.sheet.toLowerCase()) ? { ...a, sheet: now.get(a.sheet.toLowerCase())! } : a);
          rep.issues = rep.issues.map((i) => ({ ...fix(i), ...(i.rootCause ? { rootCause: fix(i.rootCause) } : {}) }));
          if (rep.rootCauses) rep.rootCauses = rep.rootCauses.map(fix);
        }
        return { ...rep, basis: 'file' };
      } finally {
        fresh.close();
      }
    }
    return { ...this.computeParity(), basis: 'file' };
  }

  private unsupportedFunctionSet(): Set<string> {
    const all = new Set<string>();
    for (const k of this.formulas.keys()) for (const f of this.graph.info(k)?.functions ?? []) all.add(f);
    const definedLower = new Set(this.ctx.names.map((n) => n.name.toUpperCase()));
    const probe = [...all].filter((f) => !this.udfs.has(f) && !definedLower.has(f) && !ALWAYS_UNSUPPORTED.has(f));
    const supported = functionsSupported(this.factory, probe);
    const out = new Set<string>();
    for (const f of all) {
      if (this.udfs.has(f) || definedLower.has(f)) continue;
      if (ALWAYS_UNSUPPORTED.has(f) || supported.get(f) === false) out.add(f);
    }
    return out;
  }

  private computeParity(): ParityReport {
    const unsupported = this.unsupportedFunctionSet();
    const volatile = this.volatileClosure();
    const { order, cyclic } = this.graph.topoOrder();
    // Position of each cell in the order: only needed when something does not match, so it is built on demand.
    let topoMap: Map<string, number> | null = null;
    const topoIndex = {
      get: (k: string): number | undefined => {
        if (!topoMap) {
          topoMap = new Map();
          for (let i = 0; i < order.length; i++) topoMap.set(order[i]!, i);
        }
        return topoMap.get(k);
      },
    };
    // Unsupported functions per (shared) function set, instead of per cell.
    const unsupOf = new Map<Set<string>, string[]>();
    const NONE: string[] = [];
    const status = new Map<string, ParityStatus>();
    const issues = new Map<string, ParityIssue>();
    const counts: Record<ParityStatus, number> = { match: 0, mismatch: 0, 'no-cache': 0, volatile: 0, 'unsupported-fn': 0, 'external-link': 0 };
    const usedUnsupported = new Set<string>();
    let nearMatchCount = 0;
    let arrayCells = 0;

    for (const key of order) {
      const [s, r, c] = parseKey(key);
      const raw = this.rawOf[s]?.cells.get(r + ':' + c);
      // The snapshot taken after the last recalculation already holds this cell's value.
      const computed = this.lastValues.get(key) ?? this.engine.getValue(s, r, c);
      const master = this.arrayMasterOf.get(key);
      if (master !== undefined) arrayCells++;
      if (master !== undefined && master !== key) {
        // Another cell of an array formula: compared with its own saved value. Statuses that
        // make the whole array unverifiable (external link, unsupported function, volatile)
        // come from the top-left cell.
        const area = this.arrayRanges.get(master);
        const mf = this.formulas.get(master);
        const ms = status.get(master);
        const base = { ...this.addr(key), formula: mf !== undefined ? displayFormula(mf) : '', cached: raw?.cached?.value ?? null, computed: engineToCellValue(computed) };
        const partOf = `part of the array formula in ${this.addr(master).ref}${area ? ` (${formatArea(area)})` : ''}`;
        let st: ParityStatus;
        let detail: string | undefined;
        let near = false;
        if (ms === 'external-link' || ms === 'unsupported-fn' || ms === 'volatile') {
          st = ms;
          detail = `${partOf}: ${issues.get(master)?.detail ?? ms}`;
        } else if (volatile.has(key)) {
          st = 'volatile';
          detail = `${partOf}; depends on a volatile cell`;
        } else if (!raw || raw.cached === undefined) {
          st = 'no-cache';
          detail = partOf;
        } else if (valuesMatch(raw.cached, computed)) {
          st = 'match';
        } else {
          st = 'mismatch';
          near = valuesNearMatch(raw.cached, computed);
          detail = near ? `${partOf}; near-match: within the old 1e-9 tolerance, not within 1e-12` : computed.type === 'error' ? `${partOf}; engine returned ${computed.value}` : partOf;
        }
        status.set(key, st);
        counts[st]++;
        if (near) nearMatchCount++;
        if (st !== 'match') issues.set(key, { ...base, status: st, ...(detail ? { detail } : {}), ...(near ? { nearMatch: true } : {}) });
        continue;
      }
      const f = this.formulas.get(key)!;
      const info = this.graph.info(key)!;
      let st: ParityStatus;
      let detail: string | undefined;
      let near = false;
      let unsup = unsupOf.get(info.functions);
      if (!unsup) {
        unsup = info.functions.size ? [...info.functions].filter((fn) => unsupported.has(fn)) : NONE;
        unsupOf.set(info.functions, unsup);
      }
      const notLoadedRef = (info.missingSheets ?? []).find((n) => this.notLoadedKinds.has(n.toLowerCase()));
      if (info.external) {
        st = 'external-link';
        detail = 'formula references another workbook';
      } else if (notLoadedRef !== undefined) {
        st = 'unsupported-fn';
        detail = `references the ${SHEET_KIND_LABEL[this.notLoadedKinds.get(notLoadedRef.toLowerCase())!]} "${notLoadedRef}", which is not loaded or evaluated`;
      } else if (unsup.length) {
        st = 'unsupported-fn';
        unsup.forEach((u) => usedUnsupported.add(u));
        detail = raw?.formulaKind === 'dataTable' ? 'what-if data table (TABLE) is computed by Excel only' : `engine does not implement ${unsup.join(', ')}`;
      } else if (volatile.has(key)) {
        st = 'volatile';
        detail = info.volatile ? `calls ${[...info.functions].filter((x) => ['NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'OFFSET', 'INDIRECT'].includes(x)).join(', ')}` : 'depends on a volatile cell';
      } else if (!raw || raw.cached === undefined) {
        st = 'no-cache';
      } else if (valuesMatch(raw.cached, computed)) {
        st = 'match';
      } else {
        st = 'mismatch';
        near = valuesNearMatch(raw.cached, computed);
        if (near) detail = `near-match: differs from the saved value by ${Math.abs((raw.cached.value as number) - (computed.value as number)).toPrecision(3)} (within the old 1e-9 relative tolerance, not within 1e-12)`;
        else if (cyclic.has(key)) {
          detail = this.raw.calc.iterate
            ? this.iterBlocked
              ? `circular reference through an array formula (${this.iterBlocked}); the host cannot iterate it`
              : `circular reference computed by host iteration (${this.iterState.converged ? 'converged' : 'did not converge'} after ${this.iterState.rounds} rounds); Excel stops iterating at its own tolerance`
            : 'circular reference (workbook does not enable iterative calculation)';
        } else if (this.raw.date1904 && [...info.functions].some((fn) => DATE_FUNCTIONS.has(fn))) detail = 'workbook uses the 1904 date system; the engine evaluates date functions in the 1900 system';
        else if (info.parseError) detail = `formula could not be parsed: ${info.parseError}`;
        else if (uses3dRef(f)) detail = 'uses a 3D reference (Sheet1:Sheet3!A1), which the engine does not evaluate';
        else if (computed.type === 'error') detail = `engine returned ${computed.value}`;
      }
      if (st === 'match' && master !== undefined) {
        const spill = this.spillBeyondRange(key);
        if (spill) {
          st = 'mismatch';
          detail = spill;
        }
      }
      counts[st]++;
      if (st === 'match') continue; // matching cells are only counted: no status entry, no issue object
      status.set(key, st);
      if (near) nearMatchCount++;
      const base = { ...this.addr(key), formula: displayFormula(f), cached: raw?.cached?.value ?? null, computed: engineToCellValue(computed) };
      issues.set(key, { ...base, status: st, ...(detail ? { detail } : {}), ...(near ? { nearMatch: true } : {}) });
    }

    // Formula cells that never reach the engine: shared formulas without their master, and
    // every formula on a sheet that is not loaded (Excel 4 macro sheets, dialog sheets).
    const extra: ParityIssue[] = [];
    for (const [key, why] of this.opaqueFormulas) {
      const raw = this.rawCellFor(key);
      extra.push({ ...this.addr(key), status: 'unsupported-fn', formula: '', cached: raw?.cached?.value ?? null, computed: null, detail: why });
    }
    for (const rs of this.raw.sheets) {
      if (rs.kind === 'worksheet') continue;
      const label = SHEET_KIND_LABEL[rs.kind];
      for (const c of [...rs.cells.values()].sort((a, b) => a.row - b.row || a.col - b.col)) {
        if (!c.formula && !c.orphanShared) continue;
        extra.push({
          sheet: rs.name, ref: formatCell(c.row, c.col), status: 'unsupported-fn', formula: c.formula ? displayFormula(c.formula) : '',
          cached: c.cached?.value ?? null, computed: null, sheetNotLoaded: true,
          detail: `formula on the ${label} "${rs.name}"; NextCell does not load or evaluate this sheet`,
        });
      }
    }
    counts['unsupported-fn'] += extra.length;

    // Root causes: a mismatch caused upstream points at the earliest non-matching precedent
    // (mismatch / unsupported-fn / external-link) through a chain of non-matching cells.
    const bad = (k: string) => {
      const st = status.get(k);
      return st === 'mismatch' || st === 'unsupported-fn' || st === 'external-link';
    };
    const rootOf = new Map<string, string>();
    const earliest = (a: string, b: string) => {
      const ia = topoIndex.get(a) ?? 0, ib = topoIndex.get(b) ?? 0;
      return ia < ib || (ia === ib && compareKeys(a, b) <= 0) ? a : b;
    };
    // The root of a bad cell is the earliest (in topological order) of rootOf(p) ?? p over
    // its bad formula precedents p. A range-minimum tree over formula-cell positions holds
    // topoIndex(rootOf(p) ?? p) for bad cells, so each range reference costs one query per
    // column instead of one step per covered cell.
    const fi = this.graph.formulaIndex();
    const rootTree = new SegTree(fi.size, false);
    for (const key of order) if (bad(key)) rootTree.set(fi.pos(key)!, topoIndex.get(key)!);
    for (const key of order) {
      if (!bad(key)) continue;
      const pos = fi.pos(key)!;
      rootTree.set(pos, Infinity); // a cell is not its own precedent here
      let best = Infinity;
      for (const a of this.graph.info(key)!.areas) fi.forEachRun(a, (lo, hi) => { best = Math.min(best, rootTree.query(lo, hi)); });
      const root = best === Infinity ? key : order[best]!;
      rootOf.set(key, root);
      rootTree.set(pos, topoIndex.get(root)!);
    }
    // Follow chains (cells inside cycles may have been resolved before their precedents).
    const finalRoot = (k: string): string => {
      let x = k;
      const seen = new Set<string>([x]);
      for (;;) {
        const nx = rootOf.get(x) ?? x;
        if (nx === x || seen.has(nx)) return nx === x ? x : earliest(x, nx);
        seen.add(nx);
        x = nx;
      }
    };
    const rootCauses = new Set<string>();
    for (const [key, issue] of issues) {
      if (issue.status !== 'mismatch') continue;
      const root = finalRoot(key);
      if (root !== key) {
        issue.rootCause = this.addr(root);
        const rs = status.get(root);
        if (!issue.detail) issue.detail = rs === 'mismatch' ? `caused upstream by ${issue.rootCause.sheet}!${issue.rootCause.ref}` : `caused upstream by ${rs} at ${issue.rootCause.sheet}!${issue.rootCause.ref}`;
      }
      rootCauses.add(root);
    }
    const sortedIssues = [...issues.entries()].sort((a, b) => compareKeys(a[0], b[0])).map(([, v]) => v);
    sortedIssues.push(...extra);
    return {
      totalFormulaCells: order.length + extra.length,
      counts,
      issues: sortedIssues,
      unsupportedFunctions: [...usedUnsupported].sort(),
      rootCauses: [...rootCauses].sort(compareKeys).map((k) => this.addr(k)),
      nearMatchCount,
      arrayCells,
      unsupportedSheets: this.unsupportedSheets(),
      provenance: this.provenance(),
    };
  }

  /**
   * For an array formula's top-left cell: whether the engine's result reaches past the
   * range recorded in the file (a dynamic array that spills further than Excel's did).
   */
  private spillBeyondRange(master: string): string | null {
    const area = this.arrayRanges.get(master);
    if (!area) return null;
    const [s] = parseKey(master);
    const rawSheet = this.rawOf[s];
    const probe = (r: number, c: number) =>
      !rawSheet?.cells.has(`${r}:${c}`) && !this.formulas.has(cellKey(s, r, c)) && this.engine.getValue(s, r, c).type !== 'empty';
    for (let c = area.c1; c <= area.c2; c++) if (probe(area.r2 + 1, c)) return `the engine's array result extends below the range ${formatArea(area)} saved in the file`;
    for (let r = area.r1; r <= area.r2; r++) if (probe(r, area.c2 + 1)) return `the engine's array result extends right of the range ${formatArea(area)} saved in the file`;
    return null;
  }

  // ---------------------------------------------------------------- unsupported content / provenance
  unsupportedSheets(): UnsupportedSheet[] {
    this.check();
    return this.notLoaded.map((x) => ({ ...x }));
  }

  provenance(): WorkbookProvenance {
    this.check();
    const application = this.raw.application?.trim() || null;
    const appVersion = this.raw.appVersion?.trim() || null;
    const fileVersionAppName = this.raw.fileVersion?.appName ?? null;
    const excelApp = !!application && /^Microsoft (Macintosh )?Excel\b/i.test(application);
    const savedByExcel = excelApp && fileVersionAppName === 'xl';
    const fullCalcOnLoad = this.raw.calc.fullCalcOnLoad;
    const caveats: string[] = [];
    if (!savedByExcel) {
      if (!application && !fileVersionAppName) caveats.push('The file does not say which application saved it, so the values saved in the file are not known to come from Excel.');
      else if (!excelApp) caveats.push(`The file was saved by ${application ?? 'an application other than Excel'}, not Microsoft Excel: the values saved in the file are that application's results, not Excel's.`);
      else caveats.push('The file names Excel as its application but lacks Excel\'s file-version marker, so the values saved in the file are not known to come from Excel.');
    }
    if (fullCalcOnLoad) caveats.push('The file asks for a full recalculation when it is opened (fullCalcOnLoad), so the values saved in the file may be stale.');
    return { application, appVersion, fileVersionAppName, savedByExcel, fullCalcOnLoad, calcId: this.raw.calc.calcId ?? null, caveats };
  }

  // ---------------------------------------------------------------- formatting
  /** Loaded worksheets by engine sheet index. */
  private loadedRawSheets(): Map<number, RawSheet> {
    const out = new Map<number, RawSheet>();
    this.rawOf.forEach((rs, si) => {
      if (rs) out.set(si, rs);
    });
    return out;
  }

  /** Last populated row/column of a sheet, merges included. */
  private sheetExtent(sheet: number): { maxRow: number; maxCol: number } {
    const e = this.populatedCells(sheet)?.extent() ?? { maxRow: 0, maxCol: 0 };
    let { maxRow, maxCol } = e;
    for (const m of this.layoutOv.get(sheet)?.merges ?? this.rawOf[sheet]?.layout.merges ?? []) {
      try {
        const a = parseArea(m);
        maxRow = Math.max(maxRow, a.r2);
        maxCol = Math.max(maxCol, a.c2);
      } catch {
        /* skip */
      }
    }
    return { maxRow, maxCol };
  }

  private cfHost(): CfHost {
    return {
      value: (sheet, row, col) => this.engine.getValue(sheet, row, col),
      extent: (sheet) => this.sheetExtent(sheet),
      epoch: () => this.calcEpoch,
      install: (sheet, anchor, template, cells) => this.installCfFormulas(sheet, anchor, template, cells),
    };
  }

  /**
   * Put a conditional-format formula for each cell into the scratch sheet. The formula is
   * written for `anchor`; relative references move with each cell as in Excel, and unqualified
   * references are pinned to the rule's own sheet.
   */
  private installCfFormulas(sheet: number, anchor: { row: number; col: number }, template: string, cells: Array<[number, number]>): { read(i: number): import('./engine/engine.js').EngineValue } | { error: string } {
    let shift: (dr: number, dc: number) => string;
    const fns = new Set<string>();
    try {
      const qualified = this.absolutize(template, sheet, anchor.row, anchor.col);
      for (const t of tokenize(qualified)) if (t.type === 'func' && t.fname) fns.add(t.fname);
      shift = compileShift(qualified);
    } catch (e) {
      return { error: `its formula could not be read (${(e as Error).message})` };
    }
    const probe = [...fns].filter((f) => !ALWAYS_UNSUPPORTED.has(f) && !this.udfs.has(f));
    const supported = functionsSupported(this.factory, probe);
    const missing = [...fns].filter((f) => ALWAYS_UNSUPPORTED.has(f) || this.udfs.has(f) || supported.get(f) === false);
    if (missing.length) return { error: `its formula uses ${missing.join(', ')}, which the engine does not evaluate` };
    if (this.cfSheet < 0) {
      this.cfSheet = this.engine.addSheet(CF_SHEET);
      this.engine.hideSheet(this.cfSheet);
      this.cfAlloc = { col: 1, row: 1 };
    }
    if (cells.length > MAX_ROW) return { error: 'too many cells' };
    if (this.cfAlloc.row + cells.length - 1 > MAX_ROW) this.cfAlloc = { col: this.cfAlloc.col + 1, row: 1 };
    const col = this.cfAlloc.col;
    const base = this.cfAlloc.row;
    const scratch = this.cfSheet;
    for (let i = 0; i < cells.length; i++) {
      const [r, c] = cells[i]!;
      try {
        this.engine.setFormula(scratch, base + i, col, '=' + shift(r - anchor.row, c - anchor.col));
      } catch (e) {
        for (let j = 0; j < i; j++) this.engine.clear(scratch, base + j, col);
        return { error: `the engine rejected its formula (${(e as Error).message})` };
      }
    }
    this.cfAlloc.row = base + cells.length;
    return { read: (i: number) => this.engine.getValue(scratch, base + i, col) };
  }

  /** The formatting model; built (and its conditional formats installed and evaluated) on first use. */
  private styleModelOrBuild(): StyleModel {
    if (!this.styleModel) {
      this.styleModel = new StyleModel(this.raw, this.loadedRawSheets(), this.cfHost());
      if (this.cfSheet >= 0) this.recalcInternal();
      this.styleModel.cf.checkErrors();
    }
    return this.styleModel;
  }

  workbookStyles(): WorkbookStyles {
    this.check();
    return this.styleModelOrBuild().workbookStyles();
  }

  sheetLayout(sheet: string): SheetLayout {
    this.check();
    const s = this.requireSheet(sheet);
    const model = this.styleModelOrBuild();
    const base = model.sheetLayout(s, this.sheetNamesList[s]);
    const out: SheetLayout = { ...base, sheet: this.sheetNamesList[s]!, merges: [...base.merges] };
    const ov = this.layoutOv.get(s);
    if (!ov) return out;
    const mdw = model.ss.maxDigitWidthPx;
    if (ov.cols.size) {
      const without = (ranges: Array<[number, number, ...number[]]>, col: number) => {
        const next: Array<[number, number, ...number[]]> = [];
        for (const r of ranges) {
          const [a, b, ...rest] = r;
          if (col < a || col > b) next.push(r);
          else {
            if (a < col) next.push([a, col - 1, ...rest]);
            if (col < b) next.push([col + 1, b, ...rest]);
          }
        }
        return next;
      };
      let widths = out.colWidths as Array<[number, number, ...number[]]>;
      let hidden = out.hiddenCols as Array<[number, number, ...number[]]>;
      for (const [col, w] of ov.cols) {
        widths = without(widths, col);
        widths.push([col, col, colWidthToPx(w, mdw)]);
        hidden = without(hidden, col);
        if (w === 0) hidden.push([col, col]);
      }
      out.colWidths = (widths as Array<[number, number, number]>).sort((x, y) => x[0] - y[0]);
      out.hiddenCols = (hidden as Array<[number, number]>).sort((x, y) => x[0] - y[0]);
    }
    if (ov.rows.size) {
      const heights = new Map(out.rowHeights);
      const hiddenRows = new Set(out.hiddenRows);
      for (const [row, pt] of ov.rows) {
        heights.set(row, ptToPx(pt));
        if (pt === 0) hiddenRows.add(row);
        else hiddenRows.delete(row);
      }
      out.rowHeights = [...heights].sort((x, y) => x[0] - y[0]);
      out.hiddenRows = [...hiddenRows].sort((x, y) => x - y);
    }
    if (ov.merges) out.merges = [...ov.merges];
    if (ov.frozen) [out.frozenRows, out.frozenCols] = ov.frozen;
    return out;
  }

  getStyles(sheet: string, range: string): RangeStyles {
    this.check();
    const s = this.requireSheet(sheet);
    const patches = this.stylePatches.get(s);
    return this.styleModelOrBuild().getStyles(s, range, patches?.size ? (r, c) => patches.get(`${r}:${c}`) : undefined);
  }

  formattingIssues(): FormattingIssue[] {
    this.check();
    return this.styleModelOrBuild().formattingIssues();
  }

  // ---------------------------------------------------------------- VBA
  vbaInventory(): VbaModule[] {
    this.check();
    if (!this.vbaCache) {
      const formulaFns = new Map<string, CellAddress[]>();
      for (const k of this.formulas.keys()) {
        for (const fn of this.graph.info(k)?.functions ?? []) {
          let l = formulaFns.get(fn);
          if (!l) formulaFns.set(fn, (l = []));
          l.push(this.addr(k));
        }
      }
      this.vbaCache = this.raw.vbaProject ? vbaInventoryFromProject(this.raw.vbaProject, formulaFns) : [];
    }
    return this.vbaCache;
  }

  // ---------------------------------------------------------------- UDF shim
  registerUdf(name: string, impl: UdfImplementation): void {
    this.check();
    const upper = name.toUpperCase().replace(/^_XLUDF\./, '');
    this.udfs.set(upper, impl);
    this.rebuildShims();
    this.recalcInternal();
  }

  /** Re-derive all UDF rewrites and scratch slots from the current formulas. */
  private rebuildUdfs() {
    if (this.scratchSheet >= 0) {
      for (const slot of this.slots) for (let c = 1; c <= slot.args.length + 1; c++) this.engine.clear(this.scratchSheet, slot.row, c);
    }
    this.slots = [];
    for (const [key, { original }] of this.udfCells) {
      if (this.formulas.get(key) === original && !this.usesUdf(key)) {
        const [s, r, c] = parseKey(key);
        this.engine.setFormula(s, r, c, '=' + original);
      }
    }
    this.udfCells.clear();
    for (const key of this.formulas.keys()) if (this.usesUdf(key)) this.rewriteUdfCell(key);
  }

  private usesUdf(key: string): boolean {
    const info = this.graph.info(key);
    if (!info) return false;
    for (const f of info.functions) if (this.udfs.has(f)) return true;
    return false;
  }

  private ensureScratch(): number {
    if (this.scratchSheet >= 0) return this.scratchSheet;
    this.scratchSheet = this.engine.addSheet(SCRATCH_SHEET);
    this.engine.hideSheet(this.scratchSheet);
    return this.scratchSheet;
  }

  /** Make a formula fragment position-independent: unprefixed refs/local names get the home sheet. */
  private absolutize(text: string, home: number, row?: number, col?: number): string {
    const toks = tokenize(text);
    let out = '';
    const homePrefix = quoteSheet(this.sheetNamesList[home]!) + '!';
    for (let i = 0; i < toks.length; i++) {
      const t = toks[i]!;
      if (t.type === 'ref' && !prefixText(t.prefix)) out += homePrefix + t.text;
      else if (t.type === 'name' && !prefixText(t.prefix) && findName(this.ctx, t.raw!, home)?.scope === home) out += homePrefix + t.text;
      else if (t.type === 'func' && (t.fname === 'ROW' || t.fname === 'COLUMN') && row !== undefined && toks[i + 1]?.type === 'rparen') {
        out += t.text + homePrefix + formatCell(row, col!);
      } else out += t.text;
    }
    return out;
  }

  private rewriteUdfCell(key: string) {
    const original = this.formulas.get(key)!;
    const [s, r, c] = parseKey(key);
    const scratch = this.ensureScratch();
    const ast = parseFormula(original);
    const emit = (node: Node): string => {
      // text of node with registered UDF calls inside it replaced by scratch refs
      const repl: Array<{ start: number; end: number; text: string }> = [];
      const visit = (n: Node) => {
        if (n.type === 'func' && this.udfs.has(n.name)) {
          repl.push({ start: n.start, end: n.end, text: this.allocSlot(n, s, scratch, emit) });
          return;
        }
        for (const ch of childrenOf(n)) visit(ch);
      };
      if (node.type === 'func' && this.udfs.has(node.name)) return this.allocSlot(node, s, scratch, emit);
      for (const ch of childrenOf(node)) visit(ch);
      let out = '';
      let pos = node.start;
      for (const x of repl.sort((a, b) => a.start - b.start)) {
        out += original.slice(pos, x.start) + x.text;
        pos = x.end;
      }
      return out + original.slice(pos, node.end);
    };
    const rewritten = emit(ast);
    this.udfCells.set(key, { original, rewritten });
    this.engine.setFormula(s, r, c, '=' + rewritten);
  }

  private allocSlot(n: Extract<Node, { type: 'func' }>, home: number, scratch: number, emit: (n: Node) => string): string {
    const args: UdfArg[] = [];
    const row = this.slots.length + 1;
    const slot: UdfSlot = { name: n.name, row, args, lastSet: false };
    this.slots.push(slot);
    n.args.forEach((a, i) => {
      if (a.type === 'missing') { args.push({ kind: 'missing' }); return; }
      if (a.type === 'ref' && a.prefix.external === undefined && a.ref.kind !== 'refError' && a.prefix.sheet2 === undefined) {
        const sheet = a.prefix.sheet !== undefined ? this.sheetIndex(a.prefix.sheet) : home;
        if (sheet >= 0) {
          args.push({ kind: 'area', sheet, area: { r1: Math.min(a.ref.r1, a.ref.r2), r2: Math.max(a.ref.r1, a.ref.r2), c1: Math.min(a.ref.c1, a.ref.c2), c2: Math.max(a.ref.c1, a.ref.c2) } });
          return;
        }
      }
      const col = i + 2;
      this.engine.setFormula(scratch, row, col, '=' + this.absolutize(emit(a), home));
      args.push({ kind: 'expr', col });
    });
    return `${quoteSheet(SCRATCH_SHEET)}!$A$${row}`;
  }

  private readUdfArg(a: UdfArg, slot: UdfSlot): CellValue | CellValue[][] {
    if (a.kind === 'missing') return null;
    if (a.kind === 'expr') return engineToCellValue(this.engine.getValue(this.scratchSheet, slot.row, a.col!));
    const ar = a.area!;
    if (ar.r1 === ar.r2 && ar.c1 === ar.c2) return engineToCellValue(this.engine.getValue(a.sheet!, ar.r1, ar.c1));
    // Whole columns/rows (A:A, 3:3) are clipped to the sheet's used range instead of
    // materialising up to 1,048,576 x 16,384 cells; at least one row/column is kept.
    const ext = this.populatedCells(a.sheet!)?.extent() ?? { maxRow: 0, maxCol: 0 };
    const r2 = Math.max(ar.r1, Math.min(ar.r2, ext.maxRow));
    const c2 = Math.max(ar.c1, Math.min(ar.c2, ext.maxCol));
    const out: CellValue[][] = [];
    for (let r = ar.r1; r <= r2; r++) {
      const row: CellValue[] = [];
      for (let c = ar.c1; c <= c2; c++) row.push(engineToCellValue(this.engine.getValue(a.sheet!, r, c)));
      out.push(row);
    }
    return out;
  }

  private udfPass(): boolean {
    let changed = false;
    for (const slot of this.slots) {
      const impl = this.udfs.get(slot.name);
      if (!impl) continue;
      const args = slot.args.map((a) => this.readUdfArg(a, slot));
      let v: CellValue;
      try {
        v = impl(...(args as CellValue[]));
        if (v === undefined) v = null;
      } catch {
        v = '#VALUE!';
      }
      if (!slot.lastSet || !Object.is(slot.last, v)) {
        slot.last = v;
        slot.lastSet = true;
        this.writeValue(this.scratchSheet, slot.row, 1, v);
        changed = true;
      }
    }
    return changed;
  }

  // ---------------------------------------------------------------- Python export
  exportPython(): string {
    this.check();
    return exportPythonScript({
      sheetNames: this.sheetNamesList,
      formulas: this.formulas,
      graph: this.graph,
      ctx: this.ctx,
      date1904: this.raw.date1904,
      iterate: this.raw.calc.iterate,
      cuts: this.cuts.map((c) => c.key),
      constants: (key) => {
        const [s, r, c] = parseKey(key);
        return this.engine.getValue(s, r, c);
      },
      populated: (sheet) => this.populated.get(sheet) ?? new Set(),
      arrayChildren: this.arrayChildren,
      arrayMasterOf: this.arrayMasterOf,
      opaqueFormulas: this.opaqueFormulas,
      notLoadedSheets: this.notLoadedKinds,
      dynamicArrays: [...this.dynamicMasters].map((k) => ({ sheet: parseKey(k)[0], area: this.arrayRanges.get(k)! })),
      sourceName: this.isNew ? 'new workbook' : this.path.split('/').pop() ?? 'workbook',
    });
  }

  // ---------------------------------------------------------------- helper sheets
  /**
   * Take the hidden helper sheets (UDF, iteration, conditional-format scratch) out of the engine
   * and put every original formula back, so the engine holds exactly the workbook's own sheets
   * (indices match sheetNamesList). Used around saves, snapshots and structural edits.
   */
  private detachHelpers(): void {
    this.teardownIteration();
    for (const [key, { original }] of this.udfCells) {
      const [s, r, c] = parseKey(key);
      this.engine.setFormula(s, r, c, '=' + original);
    }
    const helpers = [this.scratchSheet, this.iterSheet, this.cfSheet].filter((x) => x >= 0).sort((a, b) => b - a);
    for (const h of helpers) this.engine.deleteSheet(h);
    this.scratchSheet = -1;
    this.iterSheet = -1;
    this.cfSheet = -1;
    this.slots = [];
    this.udfCells.clear();
  }

  /** Undo detachHelpers: UDF and iteration shims, conditional formats; recalculates. */
  private attachHelpers(rebuildStyles: boolean): Map<string, string> {
    this.rebuildShims();
    if (rebuildStyles) this.styleModel = null;
    else if (this.styleModel) this.styleModel.resetConditional(this.cfHost());
    return this.recalcInternal();
  }

  private rebuildGraph(): void {
    this.graph = new DepGraph(this.ctx);
    for (const [key, f] of this.formulas) {
      const [s, r, c] = parseKey(key);
      this.graph.setFormula(s, r, c, f);
    }
    for (const key of this.arrayChildren) {
      const m = this.arrayMasterOf.get(key);
      if (!m) continue;
      const [s, r, c] = parseKey(key);
      const [, mr, mc] = parseKey(m);
      this.graph.setFormula(s, r, c, formatCell(mr, mc));
    }
  }

  // ---------------------------------------------------------------- host state (snapshots, clones)
  private hostState(): HostState {
    return {
      sheets: [...this.sheetNamesList],
      rawIdx: this.rawOf.map((rs) => (rs ? this.raw.sheets.indexOf(rs) : -1)),
      formulas: [...this.formulas],
      arrayChildren: [...this.arrayChildren],
      arrayMasterOf: [...this.arrayMasterOf],
      arrayRanges: [...this.arrayRanges],
      dynamicMasters: [...this.dynamicMasters],
      opaque: [...this.opaqueFormulas],
      populated: [...this.populated].map(([s, set]) => [s, [...set]]),
      names: (this.ctx.names as HostName[]).map((n) => ({ ...n })),
      tables: this.ctx.tables.map((t) => ({ ...t, area: { ...t.area }, columns: [...t.columns] })),
      cutMemory: [...this.cutMemory],
      edited: this.edited,
      stylePatches: [...this.stylePatches].map(([s, m]) => [s, [...m]]),
      layout: [...this.layoutOv].map(([s, o]) => [
        s,
        { cols: [...o.cols], rows: [...o.rows], ...(o.merges ? { merges: [...o.merges] } : {}), ...(o.frozen ? { frozen: [o.frozen[0], o.frozen[1]] as [number, number] } : {}) },
      ]),
      values: [...this.lastValues],
    };
  }

  private loadHost(h: HostState): void {
    this.sheetNamesList.splice(0, this.sheetNamesList.length, ...h.sheets);
    this.rawOf = h.rawIdx.map((i) => (i >= 0 ? this.raw.sheets[i] ?? null : null));
    this.formulas = new Map(h.formulas);
    this.arrayChildren = new Set(h.arrayChildren);
    this.arrayMasterOf = new Map(h.arrayMasterOf);
    this.arrayRanges = new Map(h.arrayRanges);
    this.dynamicMasters = new Set(h.dynamicMasters);
    this.opaqueFormulas = new Map(h.opaque);
    this.populated = new Map(h.populated.map(([s, l]) => [s, new Set(l)]));
    this.populatedIndex.clear();
    this.ctx.names.splice(0, this.ctx.names.length, ...h.names.map((n) => ({ ...n })));
    this.ctx.tables.splice(0, this.ctx.tables.length, ...h.tables);
    this.cutMemory = new Map(h.cutMemory);
    this.edited = h.edited;
    this.stylePatches = new Map(h.stylePatches.map(([s, l]) => [s, new Map(l)]));
    this.layoutOv = new Map(
      h.layout.map(([s, o]) => [s, { cols: new Map(o.cols), rows: new Map(o.rows), ...(o.merges ? { merges: [...o.merges] } : {}), ...(o.frozen ? { frozen: o.frozen } : {}) }]),
    );
    this.lastValues = new Map(h.values);
    this.styleModel = null;
    this.vbaCache = null;
    this.rebuildGraph();
  }

  /** Engine bytes + host state; the helpers must be detached. */
  private captureDetached(): WorkbookSnapshot {
    if (!this.engine.toBytes) throw new Error('This engine cannot capture its state');
    return { engine: this.engine.toBytes(), host: JSON.stringify(this.hostState()) };
  }

  private restoreDetached(snap: WorkbookSnapshot): void {
    if (!this.factory.fromBytes) throw new Error('This engine cannot restore a captured state');
    const host = JSON.parse(snap.host) as HostState;
    const engine = this.factory.fromBytes(snap.engine);
    this.engine.close();
    this.engine = engine;
    this.loadHost(host);
  }

  /** Whole state of the workbook, for undo of applyOps (see restoreSnapshot). */
  snapshot(): WorkbookSnapshot {
    this.check();
    this.detachHelpers();
    try {
      return this.captureDetached();
    } finally {
      this.attachHelpers(false);
    }
  }

  restoreSnapshot(snap: WorkbookSnapshot, opts: { returnUndo?: boolean } = {}): OpsResult & { undo?: WorkbookSnapshot } {
    this.check();
    if (!snap || !(snap.engine instanceof Uint8Array) || typeof snap.host !== 'string') throw new Error('Not a workbook snapshot');
    const before = this.valuesByAddress();
    this.detachHelpers();
    const undo = opts.returnUndo ? this.captureDetached() : undefined;
    try {
      this.restoreDetached(snap);
    } catch (e) {
      this.attachHelpers(true);
      throw e;
    }
    this.attachHelpers(true);
    const after = this.valuesByAddress();
    const changed: CellAddress[] = [];
    for (const k of new Set([...before.keys(), ...after.keys()])) {
      if (!sameEngineValue(before.get(k), after.get(k))) {
        const i = k.lastIndexOf('!');
        changed.push({ sheet: k.slice(0, i), ref: k.slice(i + 1) });
      }
    }
    return { changed, written: [], structure: true, format: true, ...(undo ? { undo } : {}) };
  }

  private valuesByAddress(): Map<string, EngineValue> {
    const out = new Map<string, EngineValue>();
    for (const [s, set] of this.populated) {
      const name = this.sheetNamesList[s];
      if (name === undefined) continue;
      for (const rc of set) {
        const [r, c] = rc.split(':').map(Number) as [number, number];
        out.set(`${name}!${formatCell(r, c)}`, this.engine.getValue(s, r, c));
      }
    }
    for (const key of this.arrayChildren) out.set(`${this.addr(key).sheet}!${this.addr(key).ref}`, this.engine.getValue(...parseKey(key)));
    return out;
  }

  /** An independent copy with its own engine (same file, same edits). */
  clone(): WorkbookImpl {
    this.check();
    this.detachHelpers();
    let snap: WorkbookSnapshot;
    try {
      snap = this.captureDetached();
    } finally {
      this.attachHelpers(false);
    }
    const engine = this.factory.fromBytes!(snap.engine);
    return new WorkbookImpl(this.path, this.raw, engine, this.factory, { isNew: this.isNew, features: this.features, restore: { host: JSON.parse(snap.host) as HostState, udfs: this.udfs } });
  }

  // ---------------------------------------------------------------- editing operations
  /** Cells written by the batch in progress (keys; remapped with the sheets). */
  private batchWritten: string[] = [];

  applyOps(ops: WorkbookOp[], opts: { returnUndo?: boolean } = {}): OpsResult & { undo?: WorkbookSnapshot } {
    this.check();
    if (!Array.isArray(ops) || ops.length === 0) throw new Error('No operations given');
    if (ops.length > 10_000) throw new Error('At most 10,000 operations per call');
    this.detachHelpers();
    let before: WorkbookSnapshot;
    try {
      before = this.captureDetached();
    } catch (e) {
      this.attachHelpers(false);
      throw e;
    }
    const st = { structure: false, format: false, styleRebuild: false };
    this.batchWritten = [];
    try {
      ops.forEach((op, i) => {
        try {
          this.applyOne(op, st);
        } catch (e) {
          const what = ops.length > 1 ? `Operation ${i + 1} of ${ops.length} (${String(op?.op)})` : String(op?.op ?? 'operation');
          throw new Error(`${what}: ${(e as Error).message}. Nothing was changed.`);
        }
      });
    } catch (e) {
      this.batchWritten = [];
      this.restoreDetached(before);
      this.attachHelpers(true);
      throw e;
    }
    this.edited = true;
    this.vbaCache = null;
    const writtenKeys = this.batchWritten;
    this.batchWritten = [];
    const changedKeys = this.attachHelpers(st.styleRebuild);
    const seen = new Set<string>();
    const written: CellAddress[] = [];
    for (const k of writtenKeys) {
      if (seen.has(k)) continue;
      seen.add(k);
      written.push(this.addr(k));
    }
    const changed = [...written];
    for (const k of [...changedKeys.keys()].sort(compareKeys)) {
      if (seen.has(k)) continue;
      seen.add(k);
      changed.push(this.addr(k));
    }
    return { changed, written, structure: st.structure, format: st.format, ...(opts.returnUndo ? { undo: before } : {}) };
  }

  private applyOne(op: WorkbookOp, st: { structure: boolean; format: boolean; styleRebuild: boolean }): void {
    if (!op || typeof op !== 'object') throw new Error('an operation must be an object');
    switch (op.op) {
      case 'addSheet': {
        const name = this.validSheetName(op.name, -1);
        const idx = this.engine.addSheet(name);
        if (idx !== this.sheetNamesList.length) throw new Error('the engine placed the new sheet unexpectedly');
        this.sheetNamesList.push(name);
        this.rawOf.push(null);
        st.structure = true;
        return;
      }
      case 'renameSheet': {
        const s = this.requireSheet(op.sheet);
        const old = this.sheetNamesList[s]!;
        const name = this.validSheetName(op.name, s);
        if (name === old) return;
        if (!this.engine.renameSheet) throw new Error('this engine cannot rename sheets');
        this.engine.renameSheet(s, name);
        for (const [k, f] of this.formulas) {
          const nf = safeRename(f, old, name);
          if (nf !== f) this.formulas.set(k, nf);
        }
        for (const n of this.ctx.names) n.refersTo = safeRename(n.refersTo, old, name);
        this.sheetNamesList[s] = name;
        this.rebuildGraph();
        st.structure = true;
        return;
      }
      case 'deleteSheet': {
        const s = this.requireSheet(op.sheet);
        const name = this.sheetNamesList[s]!;
        if (this.sheetNamesList.length <= 1) throw new Error('a workbook must keep at least one sheet');
        const users: string[] = [];
        for (const [k, f] of this.formulas) {
          const [fs] = parseKey(k);
          if (fs !== s && formulaMentionsSheet(f, name)) users.push(`${quoteSheet(this.sheetNamesList[fs]!)}!${this.addr(k).ref}`);
        }
        for (const n of this.ctx.names) if (n.scope !== s && formulaMentionsSheet(n.refersTo, name)) users.push(`the name ${n.name}`);
        if (users.length) throw new Error(`"${name}" is still used by ${users.slice(0, 6).join(', ')}${users.length > 6 ? ` and ${users.length - 6} more` : ''}; change those first`);
        for (const n of this.ctx.names) {
          if (n.scope !== s) continue;
          try {
            this.engine.deleteDefinedName?.(n.name, s);
          } catch {
            /* the engine drops names of deleted sheets itself */
          }
        }
        this.ctx.names.splice(0, this.ctx.names.length, ...this.ctx.names.filter((n) => n.scope !== s));
        this.engine.deleteSheet(s);
        this.sheetNamesList.splice(s, 1);
        this.remapSheets((x) => (x < s ? x : x === s ? null : x - 1));
        this.rebuildGraph();
        st.structure = true;
        st.format = true;
        st.styleRebuild = true;
        return;
      }
      case 'writeRange': {
        const s = this.requireSheet(op.sheet);
        const a = this.opArea(op.range);
        const rows = a.r2 - a.r1 + 1, cols = a.c2 - a.c1 + 1;
        if (!Array.isArray(op.inputs) || op.inputs.length !== rows || op.inputs.some((r) => !Array.isArray(r) || r.length !== cols)) {
          throw new Error(`inputs must be ${rows} row${rows === 1 ? '' : 's'} of ${cols} value${cols === 1 ? '' : 's'} to fill ${formatArea(a)}`);
        }
        for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) this.writeCellDetached(s, a.r1 + r, a.c1 + c, op.inputs[r]![c]!);
        return;
      }
      case 'fillFormula': {
        const s = this.requireSheet(op.sheet);
        const a = this.opArea(op.range);
        if (typeof op.formula !== 'string' || !op.formula.startsWith('=') || op.formula.length < 2) throw new Error('formula must start with "="');
        this.checkFormula(op.formula, `${this.sheetNamesList[s]}!${formatCell(a.r1, a.c1)}`);
        const shift = compileShift(op.formula);
        for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) this.writeCellDetached(s, r, c, shift(r - a.r1, c - a.c1));
        return;
      }
      case 'clearRange': {
        const s = this.requireSheet(op.sheet);
        const a = parseArea(String(op.range ?? ''));
        const cells = [...(this.populated.get(s) ?? [])]
          .map((rc) => rc.split(':').map(Number) as [number, number])
          .filter(([r, c]) => r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2)
          .sort((x, y) => x[0] - y[0] || x[1] - y[1]);
        for (const [r, c] of cells) this.writeCellDetached(s, r, c, null);
        return;
      }
      case 'defineName': {
        const name = validDefinedName(op.name);
        const ref = typeof op.refersTo === 'string' ? op.refersTo.trim().replace(/^=/, '') : '';
        if (!ref) throw new Error('refersTo must be a reference such as "Inputs!$B$2"');
        this.checkFormula('=' + ref, `name ${name}`);
        const scope = op.scope === undefined || op.scope === null ? null : this.requireSheet(op.scope);
        if (!this.engine.setDefinedName) throw new Error('this engine cannot define names');
        this.engine.setDefinedName(name, scope, ref);
        const i = this.ctx.names.findIndex((n) => n.name.toLowerCase() === name.toLowerCase() && n.scope === scope);
        const def: HostName = { name, refersTo: ref, scope };
        if (i >= 0) this.ctx.names[i] = def;
        else this.ctx.names.push(def);
        this.rebuildGraph();
        st.structure = true;
        return;
      }
      case 'deleteName': {
        const scope = op.scope === undefined || op.scope === null ? null : this.requireSheet(op.scope);
        const i = this.ctx.names.findIndex((n) => n.name.toLowerCase() === String(op.name ?? '').toLowerCase() && n.scope === scope);
        if (i < 0) throw new Error(`there is no defined name "${op.name}"${scope === null ? '' : ` local to ${this.sheetNamesList[scope]}`}`);
        this.engine.deleteDefinedName?.(this.ctx.names[i]!.name, scope);
        this.ctx.names.splice(i, 1);
        this.rebuildGraph();
        st.structure = true;
        return;
      }
      case 'formatRange': {
        const s = this.requireSheet(op.sheet);
        const a = this.opArea(op.range, 100_000);
        const p = normalisePatch(op.style ?? {});
        const outline = normaliseSide(op.outline, 'outline');
        if (!Object.keys(p).length && outline === undefined) throw new Error('nothing to format: give style and/or outline');
        if (!this.engine.patchStyle) throw new Error('this engine cannot change cell styles');
        let m = this.stylePatches.get(s);
        if (!m) this.stylePatches.set(s, (m = new Map()));
        for (let r = a.r1; r <= a.r2; r++) {
          for (let c = a.c1; c <= a.c2; c++) {
            let cp: StylePatch = p;
            if (outline !== undefined && (r === a.r1 || r === a.r2 || c === a.c1 || c === a.c2)) {
              const b: NonNullable<StylePatch['border']> = { ...(p.border ?? {}) };
              if (r === a.r1) b.top = outline;
              if (r === a.r2) b.bottom = outline;
              if (c === a.c1) b.left = outline;
              if (c === a.c2) b.right = outline;
              cp = { ...p, border: b };
            }
            if (!Object.keys(cp).length) continue;
            this.engine.patchStyle(s, r, c, toEnginePatch(cp));
            m.set(`${r}:${c}`, mergePatch(m.get(`${r}:${c}`), cp));
          }
        }
        st.format = true;
        return;
      }
      case 'setColumnWidths': {
        const s = this.requireSheet(op.sheet);
        const [c1, c2] = colSpan(op.columns);
        if (typeof op.width !== 'number' || !(op.width >= 0 && op.width <= 255)) throw new Error('width must be 0-255 characters');
        if (!this.engine.setColumnWidth) throw new Error('this engine cannot set column widths');
        const ov = this.overrideOf(s);
        for (let c = c1; c <= c2; c++) {
          this.engine.setColumnWidth(s, c, op.width);
          ov.cols.set(c, op.width);
        }
        st.format = true;
        return;
      }
      case 'setRowHeights': {
        const s = this.requireSheet(op.sheet);
        const [r1, r2] = rowSpan(op.rows);
        if (r2 - r1 >= 10_000) throw new Error('at most 10,000 rows at a time');
        if (typeof op.height !== 'number' || !(op.height >= 0 && op.height <= 409)) throw new Error('height must be 0-409 points');
        if (!this.engine.setRowHeight) throw new Error('this engine cannot set row heights');
        const ov = this.overrideOf(s);
        for (let r = r1; r <= r2; r++) {
          this.engine.setRowHeight(s, r, op.height);
          ov.rows.set(r, op.height);
        }
        st.format = true;
        return;
      }
      case 'mergeCells': {
        const s = this.requireSheet(op.sheet);
        const a = this.opArea(op.range, 100_000);
        if (a.r1 === a.r2 && a.c1 === a.c2) throw new Error('a merge needs at least two cells');
        const merges = this.currentMerges(s);
        for (const m of merges) if (intersects(parseArea(m), a)) throw new Error(`${formatArea(a)} overlaps the merged range ${m}`);
        const hidden: string[] = [];
        for (let r = a.r1; r <= a.r2; r++) {
          for (let c = a.c1; c <= a.c2; c++) {
            if (r === a.r1 && c === a.c1) continue;
            if (this.populated.get(s)?.has(`${r}:${c}`) || this.engine.getValue(s, r, c).type !== 'empty') hidden.push(formatCell(r, c));
          }
        }
        if (hidden.length) throw new Error(`merging ${formatArea(a)} would hide the contents of ${hidden.slice(0, 5).join(', ')}${hidden.length > 5 ? ` and ${hidden.length - 5} more` : ''}; clear them first`);
        this.overrideOf(s).merges = [...merges, formatArea(a)];
        st.format = true;
        return;
      }
      case 'unmergeCells': {
        const s = this.requireSheet(op.sheet);
        const a = parseArea(String(op.range ?? ''));
        const merges = this.currentMerges(s);
        const keep = merges.filter((m) => !intersects(parseArea(m), a));
        if (keep.length === merges.length) throw new Error(`there are no merged cells in ${formatArea(a)}`);
        this.overrideOf(s).merges = keep;
        st.format = true;
        return;
      }
      case 'freezePanes': {
        const s = this.requireSheet(op.sheet);
        const rows = op.rows, cols = op.columns;
        if (!Number.isInteger(rows) || rows < 0 || rows > 1000 || !Number.isInteger(cols) || cols < 0 || cols > 100) throw new Error('rows must be 0-1000 and columns 0-100');
        if (!this.engine.setFrozen) throw new Error('this engine cannot freeze panes');
        this.engine.setFrozen(s, rows, cols);
        this.overrideOf(s).frozen = [rows, cols];
        st.format = true;
        return;
      }
      default:
        throw new Error(`unknown operation "${(op as { op?: unknown }).op}"`);
    }
  }

  private opArea(range: unknown, max = MAX_OP_CELLS): Area {
    if (typeof range !== 'string') throw new Error('range must be text like "A1:C10"');
    const a = parseArea(range.replace(/\$/g, '').trim());
    const n = (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1);
    if (n > max) throw new Error(`${formatArea(a)} has ${n.toLocaleString('en-US')} cells; at most ${max.toLocaleString('en-US')} per operation`);
    return a;
  }

  private overrideOf(s: number): LayoutOverride {
    let o = this.layoutOv.get(s);
    if (!o) this.layoutOv.set(s, (o = { cols: new Map(), rows: new Map() }));
    return o;
  }

  private currentMerges(s: number): string[] {
    return (
      this.layoutOv.get(s)?.merges ??
      (this.rawOf[s]?.layout.merges ?? []).filter((m) => {
        try {
          parseArea(m);
          return true;
        } catch {
          return false;
        }
      })
    );
  }

  private validSheetName(name: unknown, self: number): string {
    if (typeof name !== 'string') throw new Error('sheet name must be text');
    const n = name.trim();
    if (!n || n.length > 31) throw new Error('sheet names must be 1-31 characters');
    if (SHEET_NAME_BAD.test(n) || n.startsWith("'") || n.endsWith("'")) throw new Error(`sheet name "${n}" contains a character Excel does not allow ([ ] : * ? / \\ or a leading/trailing ')`);
    if (n.toLowerCase() === 'history') throw new Error('"History" is reserved by Excel');
    const clash = this.engine.sheetNames().findIndex((x) => x.toLowerCase() === n.toLowerCase());
    if (clash >= 0 && clash !== self) throw new Error(`there is already a sheet named "${this.engine.sheetNames()[clash]}"`);
    if (this.notLoadedKinds.has(n.toLowerCase())) throw new Error(`the file already has a sheet named "${n}" (not loaded)`);
    return n;
  }

  private checkFormula(formula: string, where: string): void {
    try {
      parseFormula(formula.slice(1));
    } catch (e) {
      throw new Error(`${where}: the formula ${formula} could not be read (${(e as Error).message})`);
    }
  }

  /** Write one cell while the helpers are detached (no recalculation; applyOps recalculates once). */
  private writeCellDetached(s: number, row: number, col: number, input: unknown): void {
    const key = cellKey(s, row, col);
    const where = `${this.sheetNamesList[s]}!${formatCell(row, col)}`;
    const master = this.arrayMasterOf.get(key);
    if (master !== undefined && master !== key) throw new Error(`${where} is part of the array formula in ${this.addr(master).ref}; edit the array formula in its top-left cell`);
    const area = master !== undefined ? this.arrayRanges.get(master) : undefined;
    const multiCellArray = !!area && (area.r1 !== area.r2 || area.c1 !== area.c2);
    if (this.opaqueFormulas.has(key)) throw new Error(`${where}: ${this.opaqueFormulas.get(key)}`);
    const isFormula = typeof input === 'string' && input.startsWith('=') && input.length > 1;
    if (multiCellArray && !isFormula) throw new Error(`${where} is the top-left cell of the array formula ${formatArea(area!)}; it can only be given another formula`);
    if (isFormula) this.checkFormula(input as string, where);
    const typed = typeof input === 'string' && !isFormula && input !== '';
    const fmtBefore = typed ? this.engine.getNumberFormat?.(s, row, col) ?? null : null;
    if (input === null || input === undefined || input === '') this.engine.clear(s, row, col);
    else if (typeof input === 'number') {
      if (!Number.isFinite(input)) throw new Error(`${where}: ${input} is not a finite number`);
      this.engine.setNumber(s, row, col, input);
    } else if (typeof input === 'boolean') this.engine.setBoolean(s, row, col, input);
    else if (typeof input === 'string') {
      if (input.length > 32767) throw new Error(`${where}: text is longer than Excel's 32,767 characters`);
      if (isFormula && multiCellArray) this.engine.setFormula(s, row, col, input);
      else this.engine.setInput(s, row, col, input);
    } else throw new Error(`${where}: an input must be text, a number, true/false or null`);
    if (typed && fmtBefore !== null && this.engine.setNumberFormat) {
      try {
        const fmtAfter = this.engine.getNumberFormat?.(s, row, col) ?? null;
        if (fmtAfter !== fmtBefore && sameFormatCategory(fmtBefore, fmtAfter)) this.engine.setNumberFormat(s, row, col, fmtBefore);
      } catch {
        /* keep the engine's format */
      }
    }
    if (isFormula) {
      const f = (input as string).slice(1);
      this.formulas.set(key, f);
      this.graph.setFormula(s, row, col, f);
      this.populatedSet(s).add(`${row}:${col}`);
    } else {
      this.formulas.delete(key);
      this.graph.setFormula(s, row, col, null);
      if (input === null || input === undefined || input === '') this.populatedSet(s).delete(`${row}:${col}`);
      else this.populatedSet(s).add(`${row}:${col}`);
    }
    this.batchWritten.push(key);
  }

  /** Re-key every per-sheet structure after sheets were removed (map returns the new index or null). */
  private remapSheets(map: (s: number) => number | null): void {
    const rk = (key: string): string | null => {
      const [s, r, c] = parseKey(key);
      const n = map(s);
      return n === null ? null : cellKey(n, r, c);
    };
    const mapKeys = <V>(m: Map<string, V>, mv?: (v: V) => V | null): Map<string, V> => {
      const out = new Map<string, V>();
      for (const [k, v] of m) {
        const nk = rk(k);
        if (nk === null) continue;
        const nv = mv ? mv(v) : v;
        if (nv === null) continue;
        out.set(nk, nv);
      }
      return out;
    };
    const mapSet = (set: Set<string>) => new Set([...set].map(rk).filter((k): k is string => k !== null));
    const bySheet = <V>(m: Map<number, V>): Map<number, V> => {
      const out = new Map<number, V>();
      for (const [s, v] of m) {
        const n = map(s);
        if (n !== null) out.set(n, v);
      }
      return out;
    };
    this.formulas = mapKeys(this.formulas);
    this.arrayChildren = mapSet(this.arrayChildren);
    this.arrayMasterOf = mapKeys(this.arrayMasterOf, (v) => rk(v));
    this.arrayRanges = mapKeys(this.arrayRanges);
    this.dynamicMasters = mapSet(this.dynamicMasters);
    this.opaqueFormulas = mapKeys(this.opaqueFormulas);
    this.lastValues = mapKeys(this.lastValues);
    this.cutMemory = mapKeys(this.cutMemory);
    this.populated = bySheet(this.populated);
    this.populatedIndex.clear();
    this.stylePatches = bySheet(this.stylePatches);
    this.layoutOv = bySheet(this.layoutOv);
    const rawOf: (RawSheet | null)[] = [];
    this.rawOf.forEach((rs, i) => {
      const n = map(i);
      if (n !== null) rawOf[n] = rs;
    });
    this.rawOf = Array.from({ length: this.sheetNamesList.length }, (_, i) => rawOf[i] ?? null);
    for (const n of this.ctx.names) if (n.scope !== null && n.scope >= 0) n.scope = map(n.scope) ?? -1;
    const tables = this.ctx.tables.filter((t) => map(t.sheet) !== null).map((t) => ({ ...t, sheet: map(t.sheet)! }));
    this.ctx.tables.splice(0, this.ctx.tables.length, ...tables);
    this.batchWritten = this.batchWritten.map(rk).filter((k): k is string => k !== null);
    this.styleModel = null;
  }

  // ---------------------------------------------------------------- save / verify / preview
  /** Saves the workbook (.xlsx) with every original formula restored and no helper sheets; checked before it replaces anything. */
  saveAs(path: string): void {
    this.writeChecked(path, true);
  }

  /**
   * Engine output + savepatch, written to a temporary file next to `path`, read back with the
   * independent reader and compared with the workbook in memory; only then renamed over `path`.
   * With `strict`, any difference in values or formulas, or a package problem, aborts the save.
   */
  private writeChecked(path: string, strict: boolean): SaveVerification {
    this.check();
    if (!/\.xlsx$/i.test(path)) throw new Error('NextCell writes .xlsx files only (macros cannot be saved)');
    // The engine aborts the whole process (Rust panic) when it cannot create its output file, so
    // check the folder first and make sure the temporary name is free.
    let isDir = false;
    try {
      isDir = statSync(dirname(path)).isDirectory();
    } catch {
      /* missing */
    }
    if (!isDir) throw new Error(`The folder ${dirname(path)} does not exist`);
    accessSync(dirname(path), fsConstants.W_OK);
    const tmp = join(dirname(path), `.${basename(path)}.nextcell-${randomUUID().slice(0, 8)}.tmp`);
    // Values as NextCell computed them (registered UDFs, iterative calculation) before the helpers come off.
    const hostValues = new Map<string, EngineValue>();
    for (const key of this.trackedKeys()) hostValues.set(key, this.engine.getValue(...parseKey(key)));
    const shims = this.udfCells.size > 0 || this.cuts.length > 0;
    this.detachHelpers();
    try {
      // The engine refuses (aborts) to save a model with formulas it has not evaluated.
      this.engine.evaluate();
      const fixes = new Map<number, Map<string, CellValue>>();
      if (shims) {
        for (const key of this.formulas.keys()) {
          const [s, r, c] = parseKey(key);
          const want = hostValues.get(key);
          if (!want || sameEngineValue(want, this.engine.getValue(s, r, c))) continue;
          let m = fixes.get(s);
          if (!m) fixes.set(s, (m = new Map()));
          m.set(formatCell(r, c), engineToCellValue(want));
        }
      }
      this.engine.saveXlsx(tmp);
      const patch: SavePatch = {
        sheets: this.sheetNamesList.map((_, s) => {
          const lay = this.rawOf[s]?.layout;
          return {
            ...(this.layoutOv.get(s)?.merges ? { merges: this.layoutOv.get(s)!.merges } : {}),
            ...(lay && (lay.defaultRowHeight !== undefined || lay.defaultColWidth !== undefined || lay.baseColWidth !== undefined)
              ? { format: { baseColWidth: lay.baseColWidth, defaultColWidth: lay.defaultColWidth, defaultRowHeight: lay.defaultRowHeight } }
              : {}),
            ...(fixes.get(s) ? { values: fixes.get(s) } : {}),
          };
        }),
        ...(this.raw.calc.iterate ? { calc: { iterate: true, iterateCount: this.raw.calc.iterateCount, iterateDelta: this.raw.calc.iterateDelta } } : {}),
      };
      writeFileSync(tmp, patchSavedPackage(new Uint8Array(readFileSync(tmp)), patch));
      const v = this.verifyFile(tmp, hostValues);
      if (strict && (v.packageProblems.length || v.mismatches.length)) {
        throw new Error(`The written file did not match the workbook, so nothing was saved to ${basename(path)}: ${[...v.packageProblems, ...v.mismatches].slice(0, 5).join('; ')}`);
      }
      renameSync(tmp, path);
      return { ...v, path };
    } catch (e) {
      rmSync(tmp, { force: true });
      throw e;
    } finally {
      this.attachHelpers(false);
    }
  }

  /** Read a written .xlsx with calc-core's own reader and compare it with the workbook in memory. */
  verifySaved(path: string): SaveVerification {
    this.check();
    return this.verifyFile(path);
  }

  private verifyFile(path: string, values?: Map<string, EngineValue>): SaveVerification {
    const bytes = new Uint8Array(readFileSync(path));
    const problems = packageProblems(unzipSync(bytes));
    const raw = readXlsxBytes(bytes, path);
    const mismatches: string[] = [];
    const add = (m: string) => {
      if (mismatches.length < 50) mismatches.push(m);
    };
    let cellsCompared = 0, formulaCells = 0;
    const rewritten: string[] = [];
    const saved = raw.sheets.filter((r) => r.kind === 'worksheet');
    if (saved.map((r) => r.name).join('\u0001') !== this.sheetNamesList.join('\u0001')) add(`sheets: [${this.sheetNamesList.join(', ')}] saved as [${saved.map((r) => r.name).join(', ')}]`);
    this.sheetNamesList.forEach((name, s) => {
      const rs = saved.find((r) => r.name.toLowerCase() === name.toLowerCase());
      if (!rs) return;
      const keys = new Set<string>([...(this.populated.get(s) ?? []), ...rs.cells.keys()]);
      for (const k of this.arrayChildren) if (parseKey(k)[0] === s) keys.add(`${parseKey(k)[1]}:${parseKey(k)[2]}`);
      for (const rc of keys) {
        const [r, c] = rc.split(':').map(Number) as [number, number];
        const key = cellKey(s, r, c);
        if (this.opaqueFormulas.has(key)) continue;
        const at = `${name}!${formatCell(r, c)}`;
        const mine = values?.get(key) ?? this.engine.getValue(s, r, c);
        const f = this.formulas.get(key);
        const cell = rs.cells.get(rc);
        if (f !== undefined) {
          formulaCells++;
          if (!cell?.formula) add(`${at}: formula =${f} is missing from the file`);
          else if (canonicalFormula(cell.formula) !== canonicalFormula(f)) {
            // The engine drops parentheses it considers redundant: a+(b-c) is written a+b-c. Same
            // result in exact arithmetic (floating point can differ in the last digit), so reported, not refused.
            if (canonicalFormula(cell.formula, { associative: true }) === canonicalFormula(f, { associative: true })) rewritten.push(`${at}: =${f} → =${cell.formula}`);
            else add(`${at}: formula =${f} was saved as =${cell.formula}`);
          }
        } else if (cell?.formula && !cell.inArrayOf && !this.arrayChildren.has(key)) add(`${at}: the file has a formula =${cell.formula} where the workbook has none`);
        if (mine.type === 'empty') {
          if (cell?.cached && !(cell.cached.type === 'string' && cell.cached.value === '')) add(`${at}: empty cell saved as ${JSON.stringify(cell.cached.value)}`);
        } else if (!cell?.cached) add(`${at}: value ${JSON.stringify(mine.value)} is missing from the file`);
        else if (!valuesMatch(cell.cached, mine)) add(`${at}: value ${JSON.stringify(mine.value)} was saved as ${JSON.stringify(cell.cached.value)}`);
        cellsCompared++;
      }
    });
    const nameKey = (n: string, scope: string | null) => `${n.toLowerCase()}|${(scope ?? '').toLowerCase()}`;
    const savedNames = new Map(raw.definedNames.map((d) => [nameKey(d.name, d.localSheetId === null ? null : raw.sheets[d.localSheetId]?.name ?? '?'), d.refersTo]));
    for (const n of this.definedNames()) {
      if (n.scope !== null && this.sheetIndex(n.scope) < 0) continue;
      const got = savedNames.get(nameKey(n.name, n.scope));
      if (got === undefined) add(`defined name ${n.name} is missing from the file`);
      else if (canonicalFormula(got) !== canonicalFormula(n.refersTo)) add(`defined name ${n.name} = ${n.refersTo} was saved as ${got}`);
    }
    return { path, cellsCompared, formulaCells, mismatches, packageProblems: problems, ...(rewritten.length ? { rewritten } : {}) };
  }

  /**
   * What saving would drop or change, found by saving to a temporary file and reading it back:
   * package features the engine does not write (charts, pictures, pivot tables, comments, ...),
   * sheets that are not loaded, defined names, values, formulas, cell formatting and layout.
   */
  savePreview(): SavePreview {
    this.check();
    const dir = mkdtempSync(join(tmpdir(), 'nextcell-preview-'));
    const p = join(dir, 'preview.xlsx');
    const losses: SaveLoss[] = [];
    const macroEnabled = !!this.raw.vbaProject || /\.xlsm$/i.test(this.path);
    try {
      const v = this.writeChecked(p, false);
      const savedFeatures = packageFeatures(unzipSync(new Uint8Array(readFileSync(p))));
      for (const f of FEATURES) {
        const had = this.features.get(f.kind);
        if (!had?.count) continue;
        const kept = savedFeatures.get(f.kind)?.count ?? 0;
        if (kept >= had.count) continue;
        const lost = had.count - kept;
        const where = had.where.filter(Boolean);
        const label = had.count === 1 ? f.one : f.label;
        const what =
          f.kind === 'vba'
            ? 'The VBA macro project (macros, and any custom functions the cells call)'
            : `${lost === had.count ? (had.count === 1 ? '1' : `All ${had.count}`) : `${lost} of ${had.count}`} ${label}${where.length ? ` (sheets: ${where.slice(0, 4).map((w) => JSON.stringify(w)).join(', ')}${where.length > 4 ? ` and ${where.length - 4} more` : ''})` : ''}`;
        losses.push({ kind: f.kind, what, count: lost, ...(where.length ? { examples: where.slice(0, 5) } : {}) });
      }
      if (this.notLoaded.length) {
        losses.push({
          kind: 'unsupported-sheets',
          what: `${this.notLoaded.length} sheet${this.notLoaded.length === 1 ? '' : 's'} NextCell does not load (${this.notLoaded.map((u) => `${JSON.stringify(u.name)}: ${SHEET_KIND_LABEL[u.kind]}`).join(', ')})`,
          count: this.notLoaded.length,
          examples: this.notLoaded.map((u) => u.name).slice(0, 5),
        });
      }
      const nameLoss = v.mismatches.filter((m) => m.startsWith('defined name'));
      const cellLoss = v.mismatches.filter((m) => !m.startsWith('defined name'));
      if (nameLoss.length) losses.push({ kind: 'defined-names', what: `${nameLoss.length} defined name${nameLoss.length === 1 ? '' : 's'} would be missing or changed`, count: nameLoss.length, examples: nameLoss.slice(0, 5) });
      if (cellLoss.length) losses.push({ kind: 'cells', what: `${cellLoss.length}${cellLoss.length >= 50 ? '+' : ''} cell values or formulas would not be saved as they are now`, count: cellLoss.length, examples: cellLoss.slice(0, 5) });
      if (v.rewritten?.length) {
        losses.push({ kind: 'formulas-rewritten', what: `${v.rewritten.length} formula${v.rewritten.length === 1 ? ' would be' : 's would be'} rewritten by the engine without redundant parentheses (same result in exact arithmetic)`, count: v.rewritten.length, examples: v.rewritten.slice(0, 5) });
      }
      if (v.packageProblems.length) losses.push({ kind: 'package', what: `The written file has structural problems: ${v.packageProblems.slice(0, 3).join('; ')}`, count: v.packageProblems.length });
      const re = WorkbookImpl.load(p, this.factory);
      try {
        this.compareReopened(re, losses);
      } finally {
        re.close();
      }
      return { losses, macroEnabled, formulaCells: v.formulaCells };
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }

  /** Values recomputed from the saved file, and formatting/layout as the reader sees it, against now. */
  private compareReopened(re: WorkbookImpl, losses: SaveLoss[]): void {
    const volatile = this.volatileClosure();
    const valueDiffs: string[] = [];
    let valueCount = 0;
    for (const key of this.formulas.keys()) {
      if (volatile.has(key) || this.opaqueFormulas.has(key)) continue;
      const [s, r, c] = parseKey(key);
      const rs = re.sheetIndex(this.sheetNamesList[s]!);
      if (rs < 0) continue;
      const a = this.engine.getValue(s, r, c), b = re.engine.getValue(rs, r, c);
      if (sameComputed(a, b)) continue;
      valueCount++;
      if (valueDiffs.length < 5) valueDiffs.push(`${this.sheetNamesList[s]}!${formatCell(r, c)}: ${show(a)} → ${show(b)}`);
    }
    if (valueCount) losses.push({ kind: 'values', what: `${valueCount} formula cell${valueCount === 1 ? '' : 's'} would compute differently when the saved file is opened`, count: valueCount, examples: valueDiffs });
    const fmtDiffs: string[] = [];
    let fmtCount = 0;
    const layoutDiffs: string[] = [];
    const mine = this.workbookStyles(), theirs = re.workbookStyles();
    for (const name of this.sheetNamesList) {
      if (re.sheetIndex(name) < 0) continue;
      const s = this.sheetIndex(name);
      const ext = this.sheetExtent(s);
      for (const k of this.stylePatches.get(s)?.keys() ?? []) {
        const [r, c] = k.split(':').map(Number) as [number, number];
        ext.maxRow = Math.max(ext.maxRow, r);
        ext.maxCol = Math.max(ext.maxCol, c);
      }
      if (ext.maxRow > 0 && ext.maxCol > 0) {
        const rows = Math.min(ext.maxRow, Math.max(1, Math.floor(MAX_STYLE_COMPARE / ext.maxCol)));
        const range = `A1:${formatCell(rows, ext.maxCol)}`;
        const a = this.getStyles(name, range), b = re.getStyles(name, range);
        for (const [id, st] of a.added ?? []) mine.styles[id] = st;
        for (const [id, st] of b.added ?? []) theirs.styles[id] = st;
        a.ids.forEach((row, i) =>
          row.forEach((id, j) => {
            const x = mine.styles[id] ?? {}, y = theirs.styles[b.ids[i]![j]!] ?? {};
            const d = styleDiff(x, y);
            if (!d) return;
            fmtCount++;
            if (fmtDiffs.length < 5) fmtDiffs.push(`${name}!${formatCell(i + 1, j + 1)}: ${d}`);
          }),
        );
      }
      const la = this.sheetLayout(name), lb = re.sheetLayout(name);
      const what = layoutDiff(la, lb, Math.max(ext.maxRow, 1), Math.max(ext.maxCol, 1));
      if (what.length) layoutDiffs.push(`${JSON.stringify(name)}: ${what.join(', ')}`);
    }
    if (fmtCount) losses.push({ kind: 'cell-formatting', what: `The formatting of ${fmtCount} cell${fmtCount === 1 ? '' : 's'} would change`, count: fmtCount, examples: fmtDiffs });
    if (layoutDiffs.length) losses.push({ kind: 'layout', what: `Sheet layout would change on ${layoutDiffs.length} sheet${layoutDiffs.length === 1 ? '' : 's'}`, count: layoutDiffs.length, examples: layoutDiffs.slice(0, 5) });
  }

  close(): void {
    if (this.closed) return;
    this.closed = true;
    this.engine.close();
  }
}


export { analyzeFormula };

function uses3dRef(formula: string): boolean {
  try {
    return tokenize(formula).some((t) => t.prefix?.sheet2 !== undefined);
  } catch {
    return false;
  }
}

function notLoadedOf(rs: RawSheet): UnsupportedSheet {
  let formulaCount = 0, cellCount = 0;
  for (const c of rs.cells.values()) {
    if (c.formula || c.orphanShared) formulaCount++;
    if (c.formula || c.orphanShared || c.cached !== undefined) cellCount++;
  }
  return { name: rs.name, kind: rs.kind as UnsupportedSheet['kind'], state: rs.state, formulaCount, cellCount };
}

function safeRename(formula: string, from: string, to: string): string {
  try {
    return renameSheetInFormula(formula, from, to);
  } catch {
    return formula;
  }
}

function validDefinedName(name: unknown): string {
  if (typeof name !== 'string') throw new Error('name must be text');
  const n = name.trim();
  if (!/^[A-Za-z_\\][A-Za-z0-9_.\\]*$/.test(n) || n.length > 255) throw new Error(`"${n}" is not a valid name: start with a letter or underscore, then letters, digits, _ or .`);
  if (/^[A-Za-z]{1,3}[0-9]+$/.test(n) || /^[Rr]([0-9]+)?([Cc]([0-9]+)?)?$/.test(n) || /^[Cc]([0-9]+)?$/.test(n)) throw new Error(`"${n}" looks like a cell reference; choose another name`);
  if (/^(true|false)$/i.test(n)) throw new Error(`"${n}" is reserved`);
  return n;
}

function colSpan(spec: unknown): [number, number] {
  const m = typeof spec === 'string' ? /^\s*\$?([A-Za-z]{1,3})\s*(?::\s*\$?([A-Za-z]{1,3}))?\s*$/.exec(spec) : null;
  if (!m) throw new Error('columns must be like "B" or "B:D"');
  const a = colToNum(m[1]!.toUpperCase()), b = colToNum((m[2] ?? m[1]!).toUpperCase());
  if (a > MAX_COL || b > MAX_COL) throw new Error('column is beyond XFD');
  return [Math.min(a, b), Math.max(a, b)];
}

function rowSpan(spec: unknown): [number, number] {
  const m = typeof spec === 'string' ? /^\s*\$?(\d+)\s*(?::\s*\$?(\d+))?\s*$/.exec(spec) : typeof spec === 'number' ? [String(spec), String(spec)] : null;
  if (!m) throw new Error('rows must be like "3" or "3:5"');
  const a = Number(m[1]), b = Number(m[2] ?? m[1]);
  if (a < 1 || b < 1 || a > MAX_ROW || b > MAX_ROW) throw new Error('row out of range');
  return [Math.min(a, b), Math.max(a, b)];
}

function intersects(a: Area, b: Area): boolean {
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

/** Cells compared per sheet when previewing formatting changes. */
const MAX_STYLE_COMPARE = 250_000;

function sameComputed(a: EngineValue, b: EngineValue): boolean {
  if (a.type !== b.type) return a.type === 'empty' ? b.type === 'string' && b.value === '' : b.type === 'empty' && a.type === 'string' && a.value === '';
  if (a.type === 'number') {
    const x = a.value as number, y = b.value as number;
    return x === y || Math.abs(x - y) <= 1e-12 * Math.max(Math.abs(x), Math.abs(y)) || Math.abs(x - y) <= 1e-14;
  }
  return a.value === b.value;
}

function show(v: EngineValue): string {
  return v.type === 'empty' ? '(empty)' : JSON.stringify(v.value);
}

/** Plain description of what differs between two resolved styles, or null when they are the same. */
function styleDiff(a: CellStyle, b: CellStyle): string | null {
  const out: string[] = [];
  const fa = a.font ?? {}, fb = b.font ?? {};
  if ((a.fill ?? null) !== (b.fill ?? null)) out.push(`fill ${a.fill ?? 'none'} → ${b.fill ?? 'none'}`);
  if ((fa.color ?? null) !== (fb.color ?? null)) out.push(`font colour ${fa.color ?? 'automatic'} → ${fb.color ?? 'automatic'}`);
  for (const k of ['bold', 'italic', 'strike'] as const) if (!!fa[k] !== !!fb[k]) out.push(`${k} ${fa[k] ? 'on' : 'off'} → ${fb[k] ? 'on' : 'off'}`);
  if ((fa.underline ?? null) !== (fb.underline ?? null)) out.push('underline');
  if ((fa.name ?? '').toLowerCase() !== (fb.name ?? '').toLowerCase()) out.push(`font ${fa.name ?? '(default)'} → ${fb.name ?? '(default)'}`);
  if ((fa.size ?? null) !== (fb.size ?? null)) out.push(`size ${fa.size ?? '(default)'} → ${fb.size ?? '(default)'}`);
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const x = a.border?.[side], y = b.border?.[side];
    if ((x ? `${x.style} ${x.color}` : '') !== (y ? `${y.style} ${y.color}` : '')) out.push(`${side} border ${x ? `${x.style} ${x.color}` : 'none'} → ${y ? `${y.style} ${y.color}` : 'none'}`);
  }
  if ((a.hAlign ?? 'general') !== (b.hAlign ?? 'general')) out.push(`alignment ${a.hAlign ?? 'general'} → ${b.hAlign ?? 'general'}`);
  if ((a.vAlign ?? 'bottom') !== (b.vAlign ?? 'bottom')) out.push(`vertical alignment ${a.vAlign ?? 'bottom'} → ${b.vAlign ?? 'bottom'}`);
  if (!!a.wrap !== !!b.wrap) out.push(`wrap ${a.wrap ? 'on' : 'off'} → ${b.wrap ? 'on' : 'off'}`);
  if ((a.indent ?? 0) !== (b.indent ?? 0)) out.push('indent');
  return out.length ? out.join(', ') : null;
}

function layoutDiff(a: SheetLayout, b: SheetLayout, maxRow: number, maxCol: number): string[] {
  const out: string[] = [];
  const width = (l: SheetLayout, c: number) => l.colWidths.find(([x, y]) => c >= x && c <= y)?.[2] ?? l.defaultColWidthPx;
  const height = (l: SheetLayout, r: number) => l.rowHeights.find(([x]) => x === r)?.[1] ?? l.defaultRowHeightPx;
  const hiddenCol = (l: SheetLayout, c: number) => l.hiddenCols.some(([x, y]) => c >= x && c <= y);
  let cols = 0, rows = 0, hidden = 0;
  for (let c = 1; c <= Math.min(maxCol, 2000); c++) {
    if (width(a, c) !== width(b, c)) cols++;
    if (hiddenCol(a, c) !== hiddenCol(b, c)) hidden++;
  }
  for (let r = 1; r <= Math.min(maxRow, 20000); r++) {
    if (height(a, r) !== height(b, r)) rows++;
    if (a.hiddenRows.includes(r) !== b.hiddenRows.includes(r)) hidden++;
  }
  if (cols) out.push(`${cols} column width${cols === 1 ? '' : 's'}`);
  if (rows) out.push(`${rows} row height${rows === 1 ? '' : 's'}`);
  if (hidden) out.push(`${hidden} hidden row/column setting${hidden === 1 ? '' : 's'}`);
  const ma = [...a.merges].sort().join(','), mb = [...b.merges].sort().join(',');
  if (ma !== mb) out.push('merged cells');
  if (a.frozenRows !== b.frozenRows || a.frozenCols !== b.frozenCols) out.push('frozen panes');
  if (a.showGridLines !== b.showGridLines) out.push('gridlines');
  if ((a.tabColor ?? null) !== (b.tabColor ?? null)) out.push('tab colour');
  return out;
}
