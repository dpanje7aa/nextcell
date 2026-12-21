/**
 * Read-only view of a workbook straight from the file: the values Excel saved, the
 * formulas as text, and the formatting. Nothing is calculated and the engine is not
 * loaded, so it is ready in a fraction of the time (and memory) the full workbook needs.
 * The desktop app shows it while the full workbook loads, and keeps it when the full
 * workbook cannot be loaded at all.
 */
import { randomUUID } from 'node:crypto';
import { readFileSync, statSync } from 'node:fs';
import { unzipSync } from 'fflate';
import type {
  CellData, CellValue, DefinedName, FormattingIssue, LoadEstimate, LoadOptions, ParityReport, RangeStyles, SetCellResult, SheetInfo, SheetLayout,
  UnsupportedSheet, VbaModule, Workbook, WorkbookStyles, CellAddress,
} from './contract.js';
import type { EngineValue } from './engine/engine.js';
import { normaliseDialect } from './formula/rewrite.js';
import { formatValue } from './format.js';
import { formatArea, formatCell, parseArea, parseCell } from './refs.js';
import type { CfHost } from './styles/conditional.js';
import { StyleModel } from './styles/model.js';
import { displayFormula } from './values.js';
import { readXlsxFiles, type RawCell, type RawSheet, type RawWorkbook } from './xlsx/reader.js';
import { child, children, parseXml } from './xlsx/xml.js';

/** Number-format codes Excel defines by id (ECMA-376 18.8.30, en-US). */
const BUILTIN_FORMATS: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'mm-dd-yy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yy h:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
};

/** Number-format code of each cell style (cellXfs index), from xl/styles.xml. */
export function numberFormatsOf(stylesXml: string | undefined): string[] {
  if (!stylesXml) return [];
  const ss = child(parseXml(stylesXml), 'styleSheet');
  const custom = new Map<number, string>();
  for (const nf of children(child(ss, 'numFmts'), 'numFmt')) {
    const id = Number(nf.attrs.numFmtId);
    if (Number.isFinite(id) && nf.attrs.formatCode !== undefined) custom.set(id, nf.attrs.formatCode);
  }
  return children(child(ss, 'cellXfs'), 'xf').map((xf) => {
    const id = Number(xf.attrs.numFmtId ?? 0);
    return custom.get(id) ?? BUILTIN_FORMATS[id] ?? 'General';
  });
}

const NOT_YET = 'The workbook is still loading: it shows the values saved in the file and cannot be edited or recalculated yet.';

interface SheetView {
  raw: RawSheet;
  info?: SheetInfo;
}

export class PreviewWorkbook implements Workbook {
  readonly id = randomUUID();
  readonly preview = true;
  private sheets: SheetView[];
  private formats: string[];
  private styleModel: StyleModel | null = null;
  private closed = false;

  constructor(readonly path: string, private raw: RawWorkbook) {
    this.sheets = raw.sheets.filter((s) => s.kind === 'worksheet').map((s) => ({ raw: s }));
    this.formats = numberFormatsOf(raw.stylesXml);
  }

  static load(path: string): PreviewWorkbook {
    let files: Record<string, Uint8Array>;
    try {
      files = unzipSync(new Uint8Array(readFileSync(path)));
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code) throw e;
      throw new Error(`${path} is not a valid xlsx/xlsm (zip) file: ${(e as Error).message}`);
    }
    return new PreviewWorkbook(path, readXlsxFiles(files, path));
  }

  private check() {
    if (this.closed) throw new Error('Workbook is closed');
  }
  private index(name: string): number {
    const lower = name.toLowerCase();
    const i = this.sheets.findIndex((s) => s.raw.name.toLowerCase() === lower);
    if (i < 0) throw new Error(`Unknown sheet "${name}"`);
    return i;
  }

  getSheets(): SheetInfo[] {
    this.check();
    return this.sheets.map((sv, index) => {
      if (!sv.info) {
        let minRow = Infinity, maxRow = 0, minCol = Infinity, maxCol = 0, formulaCount = 0;
        for (const c of sv.raw.cells.values()) {
          if (c.formula && !(c.inArrayOf && c.formulaKind !== 'dataTable')) formulaCount++;
          if (c.cached === undefined && !c.formula) continue;
          if (c.row < minRow) minRow = c.row;
          if (c.row > maxRow) maxRow = c.row;
          if (c.col < minCol) minCol = c.col;
          if (c.col > maxCol) maxCol = c.col;
        }
        sv.info = {
          name: sv.raw.name, index,
          usedRange: maxRow ? formatArea({ r1: minRow, c1: minCol, r2: maxRow, c2: maxCol }) : null,
          rowCount: maxRow, columnCount: maxCol, formulaCount,
        };
      }
      return sv.info;
    });
  }

  private valueOf(c: RawCell | undefined): EngineValue {
    return c?.cached ? { type: c.cached.type, value: c.cached.value } : { type: 'empty', value: null };
  }

  private cellData(sv: SheetView, row: number, col: number): CellData {
    const c = sv.raw.cells.get(`${row}:${col}`);
    const v = this.valueOf(c);
    const data: CellData = { ref: formatCell(row, col), type: v.type, value: v.type === 'empty' ? null : (v.value as CellValue), formatted: '' };
    if (v.type !== 'empty') {
      const r = formatValue(v, this.formats[c?.styleIndex ?? 0] ?? 'General', this.raw.date1904);
      data.formatted = r.text;
      if (r.fallback) data.formatFallback = true;
      if (r.color) data.formatColor = r.color;
    }
    if (!c) return data;
    const child_ = c.inArrayOf !== undefined && c.formulaKind !== 'dataTable';
    if (c.formula && !child_) {
      let f = c.formula;
      if (c.formulaKind !== 'dataTable') {
        try {
          f = normaliseDialect(f);
        } catch {
          /* shown as written */
        }
      }
      data.formula = displayFormula(f);
    }
    const master = child_ ? sv.raw.cells.get((() => { const m = parseCell(c.inArrayOf!); return `${m.row}:${m.col}`; })()) : c;
    if (master && master.formulaKind === 'array' && master.formula && master.formulaRef) {
      try {
        const a = parseArea(master.formulaRef);
        if (a.r1 !== a.r2 || a.c1 !== a.c2 || master !== c) data.arrayRange = formatArea(a);
      } catch {
        /* no range */
      }
    }
    return data;
  }

  getCell(sheet: string, ref: string): CellData {
    this.check();
    const { row, col } = parseCell(ref);
    return this.cellData(this.sheets[this.index(sheet)]!, row, col);
  }

  getCells(sheet: string, range: string): CellData[][] {
    this.check();
    const sv = this.sheets[this.index(sheet)]!;
    const a = parseArea(range);
    const cells = (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1);
    if (cells > 2_000_000) throw new Error(`Range ${range} is too large (${cells} cells)`);
    const out: CellData[][] = [];
    for (let r = a.r1; r <= a.r2; r++) {
      const row: CellData[] = [];
      for (let c = a.c1; c <= a.c2; c++) row.push(this.cellData(sv, r, c));
      out.push(row);
    }
    return out;
  }

  definedNames(): DefinedName[] {
    this.check();
    return this.raw.definedNames.map((d) => ({ name: d.name, refersTo: d.refersTo, scope: d.localSheetId === null ? null : this.raw.sheets[d.localSheetId]?.name ?? null }));
  }

  unsupportedSheets(): UnsupportedSheet[] {
    return [];
  }

  // ---------------------------------------------------------------- formatting
  private styles(): StyleModel {
    if (!this.styleModel) {
      const extents = new Map<number, { maxRow: number; maxCol: number }>();
      const host: CfHost = {
        value: (s, r, c) => this.valueOf(this.sheets[s]?.raw.cells.get(`${r}:${c}`)),
        extent: (s) => {
          let e = extents.get(s);
          if (!e) {
            const info = this.getSheets()[s];
            e = { maxRow: info?.rowCount ?? 0, maxCol: info?.columnCount ?? 0 };
            for (const m of this.sheets[s]?.raw.layout.merges ?? []) {
              try {
                const a = parseArea(m);
                e.maxRow = Math.max(e.maxRow, a.r2);
                e.maxCol = Math.max(e.maxCol, a.c2);
              } catch {
                /* ignore a malformed merge */
              }
            }
            extents.set(s, e);
          }
          return e;
        },
        // Formula-based conditional formats need the engine: they appear once the workbook has loaded.
        install: () => ({ error: 'not evaluated while the workbook is loading' }),
        epoch: () => 0,
      };
      this.styleModel = new StyleModel(this.raw, new Map(this.sheets.map((sv, i) => [i, sv.raw])), host);
    }
    return this.styleModel;
  }
  workbookStyles(): WorkbookStyles {
    this.check();
    return this.styles().workbookStyles();
  }
  sheetLayout(sheet: string): SheetLayout {
    this.check();
    const s = this.index(sheet);
    const base = this.styles().sheetLayout(s, this.sheets[s]!.raw.name);
    return { ...base, sheet: this.sheets[s]!.raw.name, merges: [...base.merges] };
  }
  getStyles(sheet: string, range: string): RangeStyles {
    this.check();
    return this.styles().getStyles(this.index(sheet), range);
  }
  formattingIssues(): FormattingIssue[] {
    return [];
  }

  // ---------------------------------------------------------------- not available
  /** Which cells call a VBA function is only known once the formulas are analysed. */
  vbaInventory(): VbaModule[] { throw new Error(NOT_YET); }
  setCell(): SetCellResult { throw new Error(NOT_YET); }
  recalc(): void { throw new Error(NOT_YET); }
  precedents(): CellAddress[] { throw new Error(NOT_YET); }
  dependents(): CellAddress[] { throw new Error(NOT_YET); }
  parityReport(): ParityReport { throw new Error(NOT_YET); }
  registerUdf(): void { throw new Error(NOT_YET); }
  exportPython(): string { throw new Error(NOT_YET); }
  saveAs(): void { throw new Error(NOT_YET); }
  close(): void {
    this.closed = true;
    this.styleModel = null;
    (this as unknown as { raw: RawWorkbook | null }).raw = null;
    this.sheets = [];
  }
}

// Measured on synthetic models of 0.5 and 2.9 million formula cells (scripts/profile-load.ts):
// about 11 MB of engine-process heap per MB of sheet XML for the full workbook, 3.5 MB for the preview.
const FULL_HEAP_PER_XML_MB = 11;
const PREVIEW_HEAP_PER_XML_MB = 3.5;
const BASE_MB = 150;

/** Sizes read from the zip directory (nothing is decompressed) and a memory estimate from them. */
export function estimateLoad(path: string): LoadEstimate {
  const fileBytes = statSync(path).size;
  let sheetXmlBytes = 0, uncompressedBytes = 0, sheets = 0;
  unzipSync(new Uint8Array(readFileSync(path)), {
    filter: (f) => {
      uncompressedBytes += f.originalSize;
      if (/^xl\/(worksheets|macrosheets|dialogsheets)\/[^/]+\.xml$/i.test(f.name)) {
        sheetXmlBytes += f.originalSize;
        sheets++;
      }
      return false;
    },
  });
  const mb = sheetXmlBytes / 1048576;
  return {
    fileBytes, uncompressedBytes, sheetXmlBytes, sheetParts: sheets,
    estimatedCells: Math.round(sheetXmlBytes / 62),
    estimatedHeapMB: Math.round(BASE_MB + mb * FULL_HEAP_PER_XML_MB),
    estimatedPreviewHeapMB: Math.round(BASE_MB + mb * PREVIEW_HEAP_PER_XML_MB),
  };
}

export type { LoadOptions };
