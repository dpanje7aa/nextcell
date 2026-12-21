/**
 * Independent xlsx/xlsm reader (zip + XML), used to obtain what Excel saved in
 * the file — cached values, formulas, defined names, date system — without
 * going through the calculation engine.
 */
import { readFileSync } from 'node:fs';
import { unzipSync } from 'fflate';
import { cellKey, colToNum, formatCell, parseArea, parseCell } from '../refs.js';
import { shiftFormula } from '../formula/tokenizer.js';
import { child, children, decodeOoxmlEscapes, descendants, parseXml, type XmlElement } from './xml.js';

export type RawValue =
  | { type: 'number'; value: number }
  | { type: 'string'; value: string }
  | { type: 'boolean'; value: boolean }
  | { type: 'error'; value: string };

export interface RawCell {
  row: number;
  col: number;
  /** Cached value as saved by the authoring application; undefined when there is no <v>/<is>. */
  cached?: RawValue;
  /** Formula text without "=" (shared formulas already translated to this cell). */
  formula?: string;
  formulaKind?: 'normal' | 'shared' | 'array' | 'dataTable';
  /** For array / dataTable masters: the range the formula covers. */
  formulaRef?: string;
  /** Array master written as a dynamic array (cell metadata cm=, Excel 365): its spill can change size. */
  dynamicArray?: boolean;
  /** True when this cell is a non-master cell inside an array or data-table range. */
  inArrayOf?: string;
  /** Shared-formula child whose master (si) is missing: the formula cannot be reconstructed. */
  orphanShared?: boolean;
  /** Raw t attribute. */
  t?: string;
  /** Whether the cell XML contains a <v> element. */
  hasV?: boolean;
  styleIndex?: number;
}

export interface RawTableStyle {
  name: string;
  showRowStripes: boolean;
  showColumnStripes: boolean;
  showFirstColumn: boolean;
  showLastColumn: boolean;
}

export interface RawTable {
  style?: RawTableStyle;
  name: string;
  displayName: string;
  ref: string;
  headerRowCount: number;
  totalsRowCount: number;
  columns: string[];
  sheet: string;
}

export interface RawSheet {
  name: string;
  sheetId: string;
  state: 'visible' | 'hidden' | 'veryHidden';
  kind: 'worksheet' | 'chartsheet' | 'macrosheet' | 'dialogsheet';
  path: string;
  cells: Map<string, RawCell>; // key "row:col"
  /** Number of <v> elements in the raw sheet XML (independent tally for verification). */
  rawValueElementCount: number;
  dimension?: string;
  tables: RawTable[];
  /** Geometry, view and formatting elements (resolved by xlsx/styles.ts). */
  layout: RawLayout;
}

export interface RawRowInfo {
  /** Height in points when set (customHeight or ht). */
  ht?: number;
  hidden?: boolean;
  /** Row default style (cellXfs index) when customFormat is set. */
  s?: number;
}

export interface RawLayout {
  cols: Array<{ min: number; max: number; width?: number; hidden: boolean; style?: number }>;
  rows: Map<number, RawRowInfo>;
  merges: string[];
  pane?: { xSplit: number; ySplit: number; state: string; topLeftCell?: string };
  showGridLines: boolean;
  tabColor?: XmlElement;
  baseColWidth?: number;
  defaultColWidth?: number;
  defaultRowHeight?: number;
  /** <conditionalFormatting> elements (main namespace) in document order. */
  conditional: XmlElement[];
  /** x14 conditional formats from extLst (only reported, see styles). */
  conditionalX14: XmlElement[];
  /** The sheet has a drawing part (embedded charts, pictures, shapes, text boxes). */
  hasDrawing: boolean;
  /** The sheet has a legacy VML drawing (comments, form controls). */
  hasLegacyDrawing: boolean;
}

export const emptyLayout = (): RawLayout => ({ cols: [], rows: new Map(), merges: [], showGridLines: true, conditional: [], conditionalX14: [], hasDrawing: false, hasLegacyDrawing: false });

export interface RawDefinedName {
  name: string;
  refersTo: string;
  localSheetId: number | null;
  hidden: boolean;
}

export interface RawWorkbook {
  path: string;
  sheets: RawSheet[];
  sharedStrings: string[];
  date1904: boolean;
  definedNames: RawDefinedName[];
  /** External workbook targets, index 0 corresponds to [1] in formulas. */
  externalLinks: string[];
  calc: { iterate: boolean; iterateCount?: number; iterateDelta?: number; fullCalcOnLoad: boolean; calcId?: string };
  vbaProject?: Uint8Array;
  /** xl/styles.xml and the theme part, as text (parsed on demand by xlsx/styles.ts). */
  stylesXml?: string;
  themeXml?: string;
  application?: string;
  /** docProps/app.xml AppVersion */
  appVersion?: string;
  /** workbook.xml fileVersion (Excel writes appName="xl") */
  fileVersion?: { appName?: string; lastEdited?: string; lowestEdited?: string; rupBuild?: string };
  tables: RawTable[];
}

const rk = (row: number, col: number) => `${row}:${col}`;

function resolveTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (baseDir ? baseDir.split('/') : []).concat(target.split('/'));
  const out: string[] = [];
  for (const p of parts) {
    if (p === '' || p === '.') continue;
    if (p === '..') out.pop();
    else out.push(p);
  }
  return out.join('/');
}

function readRels(files: Record<string, Uint8Array>, partPath: string): Map<string, { type: string; target: string; external: boolean }> {
  const dir = partPath.includes('/') ? partPath.slice(0, partPath.lastIndexOf('/')) : '';
  const base = partPath.slice(partPath.lastIndexOf('/') + 1);
  const relsPath = (dir ? dir + '/' : '') + '_rels/' + base + '.rels';
  const out = new Map<string, { type: string; target: string; external: boolean }>();
  const data = files[relsPath];
  if (!data) return out;
  const root = parseXml(new TextDecoder().decode(data));
  for (const r of descendants(root, 'Relationship')) {
    const external = r.attrs.TargetMode === 'External';
    out.set(r.attrs.Id!, { type: r.attrs.Type ?? '', target: external ? r.attrs.Target! : resolveTarget(dir, r.attrs.Target ?? ''), external });
  }
  return out;
}

function textOf(el: XmlElement | undefined): string {
  if (!el) return '';
  // concatenate <t> descendants, skipping phonetic runs (<rPh>)
  let s = '';
  const visit = (e: XmlElement) => {
    for (const c of e.children) {
      if (c.name === 'rPh' || c.name === 'phoneticPr') continue;
      if (c.name === 't') s += c.text;
      else visit(c);
    }
  };
  if (el.name === 't') return decodeOoxmlEscapes(el.text);
  visit(el);
  return decodeOoxmlEscapes(s);
}

/** Excel serial for an ISO date-time string, honouring the 1904 system. */
export function isoToSerial(iso: string, date1904: boolean): number {
  const d = new Date(/[zZ]|[+-]\d\d:?\d\d$/.test(iso) ? iso : iso + 'Z');
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  return (d.getTime() - epoch) / 86400000;
}

const decoder = new TextDecoder();

export function readXlsx(path: string): RawWorkbook {
  return readXlsxBytes(new Uint8Array(readFileSync(path)), path);
}

export function readXlsxBytes(bytes: Uint8Array, path = '<memory>'): RawWorkbook {
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes);
  } catch (e) {
    throw new Error(`${path} is not a valid xlsx/xlsm (zip) file: ${(e as Error).message}`);
  }
  const get = (p: string) => files[p];
  const text = (p: string) => {
    const d = get(p);
    return d ? decoder.decode(d) : undefined;
  };

  // Locate the workbook part through the package relationships.
  const pkgRels = readRels(files, '');
  let wbPath = 'xl/workbook.xml';
  for (const r of pkgRels.values()) if (r.type.endsWith('/officeDocument')) wbPath = r.target;
  const wbXml = text(wbPath);
  if (!wbXml) throw new Error(`${path}: workbook part ${wbPath} not found (xlsb and xls are not supported)`);
  const wb = parseXml(wbXml);
  const workbookEl = child(wb, 'workbook')!;
  const wbRels = readRels(files, wbPath);
  const wbPr = child(workbookEl, 'workbookPr');
  const date1904 = wbPr ? /^(1|true)$/i.test(wbPr.attrs.date1904 ?? '') : false;
  const calcPr = child(workbookEl, 'calcPr');

  // Shared strings
  const sharedStrings: string[] = [];
  for (const r of wbRels.values()) {
    if (r.type.endsWith('/sharedStrings')) {
      const sst = text(r.target);
      if (sst) for (const si of children(child(parseXml(sst), 'sst'), 'si')) sharedStrings.push(textOf(si));
    }
  }

  // External links, in the order of <externalReferences>
  const externalLinks: string[] = [];
  for (const er of children(child(workbookEl, 'externalReferences'), 'externalReference')) {
    const rel = wbRels.get(er.attrs.id ?? er.attrs['r:id'] ?? '');
    let target = rel?.target ?? '';
    if (rel) {
      const linkRels = readRels(files, rel.target);
      const first = [...linkRels.values()][0];
      if (first) target = first.target;
    }
    externalLinks.push(target);
  }

  const sheets: RawSheet[] = [];
  const allTables: RawTable[] = [];
  for (const s of children(child(workbookEl, 'sheets'), 'sheet')) {
    const rid = s.attrs.id ?? s.attrs['r:id'] ?? '';
    const rel = wbRels.get(rid);
    const target = rel?.target ?? '';
    const type = rel?.type ?? '';
    const kind: RawSheet['kind'] = type.endsWith('/chartsheet') ? 'chartsheet' : /macrosheet|xlMacrosheet|xlIntlMacrosheet/i.test(type) ? 'macrosheet' : type.endsWith('/dialogsheet') ? 'dialogsheet' : 'worksheet';
    const sheet: RawSheet = {
      name: s.attrs.name ?? '',
      sheetId: s.attrs.sheetId ?? '',
      state: (s.attrs.state as RawSheet['state']) ?? 'visible',
      kind,
      path: target,
      cells: new Map(),
      rawValueElementCount: 0,
      tables: [],
      layout: emptyLayout(),
    };
    sheets.push(sheet);
    if (kind === 'chartsheet' || !target) continue;
    const xml = text(target);
    if (!xml) continue;
    sheet.rawValueElementCount = (xml.match(/<(?:[A-Za-z0-9_]+:)?v(?:\s[^>]*)?\/?>/g) ?? []).length;
    readSheetXml(xml, sheet, sharedStrings, date1904);
    // tables
    const sRels = readRels(files, target);
    for (const r of sRels.values()) {
      if (!r.type.endsWith('/table')) continue;
      const tx = text(r.target);
      if (!tx) continue;
      const t = child(parseXml(tx), 'table');
      if (!t) continue;
      const table: RawTable = {
        name: t.attrs.name ?? t.attrs.displayName ?? '',
        displayName: t.attrs.displayName ?? t.attrs.name ?? '',
        ref: t.attrs.ref ?? '',
        headerRowCount: t.attrs.headerRowCount !== undefined ? Number(t.attrs.headerRowCount) : 1,
        totalsRowCount: t.attrs.totalsRowCount !== undefined ? Number(t.attrs.totalsRowCount) : 0,
        columns: children(child(t, 'tableColumns'), 'tableColumn').map((c) => c.attrs.name ?? ''),
        sheet: sheet.name,
      };
      const tsi = child(t, 'tableStyleInfo');
      if (tsi) {
        const on = (v: string | undefined) => /^(1|true)$/i.test(v ?? '');
        table.style = { name: tsi.attrs.name ?? '', showRowStripes: on(tsi.attrs.showRowStripes), showColumnStripes: on(tsi.attrs.showColumnStripes), showFirstColumn: on(tsi.attrs.showFirstColumn), showLastColumn: on(tsi.attrs.showLastColumn) };
      }
      sheet.tables.push(table);
      allTables.push(table);
    }
  }

  const definedNames: RawDefinedName[] = children(child(workbookEl, 'definedNames'), 'definedName').map((d) => ({
    name: d.attrs.name ?? '',
    refersTo: d.text.trim(),
    localSheetId: d.attrs.localSheetId !== undefined ? Number(d.attrs.localSheetId) : null,
    hidden: /^(1|true)$/i.test(d.attrs.hidden ?? ''),
  }));

  let vbaProject: Uint8Array | undefined;
  for (const r of wbRels.values()) if (r.type.endsWith('/vbaProject')) vbaProject = get(r.target);
  if (!vbaProject) vbaProject = get('xl/vbaProject.bin');

  let stylesXml: string | undefined;
  let themeXml: string | undefined;
  for (const r of wbRels.values()) {
    if (r.type.endsWith('/styles')) stylesXml = text(r.target);
    else if (r.type.endsWith('/theme')) themeXml = text(r.target);
  }
  stylesXml ??= text('xl/styles.xml');
  themeXml ??= text('xl/theme/theme1.xml');

  const app = text('docProps/app.xml');
  const appMatch = app ? /<(?:\w+:)?Application>([^<]*)</.exec(app) : null;
  const appVersionMatch = app ? /<(?:\w+:)?AppVersion>([^<]*)</.exec(app) : null;
  const fv = child(workbookEl, 'fileVersion');

  return {
    path,
    sheets,
    sharedStrings,
    date1904,
    definedNames,
    externalLinks,
    calc: {
      iterate: /^(1|true)$/i.test(calcPr?.attrs.iterate ?? ''),
      iterateCount: calcPr?.attrs.iterateCount !== undefined ? Number(calcPr.attrs.iterateCount) : undefined,
      iterateDelta: calcPr?.attrs.iterateDelta !== undefined ? Number(calcPr.attrs.iterateDelta) : undefined,
      fullCalcOnLoad: /^(1|true)$/i.test(calcPr?.attrs.fullCalcOnLoad ?? ''),
      calcId: calcPr?.attrs.calcId,
    },
    vbaProject,
    stylesXml,
    themeXml,
    application: appMatch?.[1],
    appVersion: appVersionMatch?.[1],
    fileVersion: fv ? { appName: fv.attrs.appName, lastEdited: fv.attrs.lastEdited, lowestEdited: fv.attrs.lowestEdited, rupBuild: fv.attrs.rupBuild } : undefined,
    tables: allTables,
  };
}

function readSheetXml(xml: string, sheet: RawSheet, sst: string[], date1904: boolean): void {
  const root = parseXml(xml);
  const ws = root.children.find((c) => c.name === 'worksheet' || c.name === 'macrosheet' || c.name === 'dialogsheet');
  if (!ws) return;
  sheet.dimension = child(ws, 'dimension')?.attrs.ref;
  readLayout(ws, sheet.layout);
  const sheetData = child(ws, 'sheetData');
  if (!sheetData) return;
  const sharedMasters = new Map<string, { formula: string; row: number; col: number }>();
  const pendingShared: RawCell[] = [];
  const sharedSi = new Map<RawCell, string>();
  const arrays: Array<{ master: RawCell; area: ReturnType<typeof parseArea>; kind: 'array' | 'dataTable' }> = [];
  let rowNum = 0;
  for (const rowEl of children(sheetData, 'row')) {
    rowNum = rowEl.attrs.r !== undefined ? Number(rowEl.attrs.r) : rowNum + 1;
    const ra = rowEl.attrs;
    if (ra.ht !== undefined || ra.hidden !== undefined || ra.customFormat !== undefined) {
      const info: RawRowInfo = {};
      if (ra.ht !== undefined && Number.isFinite(Number(ra.ht))) info.ht = Number(ra.ht);
      if (/^(1|true)$/i.test(ra.hidden ?? '')) info.hidden = true;
      if (/^(1|true)$/i.test(ra.customFormat ?? '') && ra.s !== undefined) info.s = Number(ra.s);
      if (info.ht !== undefined || info.hidden || info.s !== undefined) sheet.layout.rows.set(rowNum, info);
    }
    let colNum = 0;
    for (const c of children(rowEl, 'c')) {
      if (c.attrs.r) {
        const rc = parseCell(c.attrs.r);
        colNum = rc.col;
        if (rc.row !== rowNum) rowNum = rc.row;
      } else colNum += 1;
      const cell: RawCell = { row: rowNum, col: colNum };
      const t = c.attrs.t;
      if (t) cell.t = t;
      if (c.attrs.s !== undefined) cell.styleIndex = Number(c.attrs.s);
      const vEl = child(c, 'v');
      if (vEl) cell.hasV = true;
      if (t === 'inlineStr') {
        const is = child(c, 'is');
        if (is) cell.cached = { type: 'string', value: textOf(is) };
        else if (vEl) cell.cached = { type: 'string', value: decodeOoxmlEscapes(vEl.text) };
      } else if (vEl) {
        const raw = vEl.text;
        switch (t) {
          case 's': {
            const idx = Number(raw);
            cell.cached = { type: 'string', value: sst[idx] ?? '' };
            break;
          }
          case 'str':
            cell.cached = { type: 'string', value: decodeOoxmlEscapes(raw) };
            break;
          case 'b':
            cell.cached = { type: 'boolean', value: raw.trim() === '1' || raw.trim().toLowerCase() === 'true' };
            break;
          case 'e':
            cell.cached = { type: 'error', value: raw.trim() };
            break;
          case 'd':
            cell.cached = { type: 'number', value: isoToSerial(raw.trim(), date1904) };
            break;
          default: {
            const s = raw.trim();
            if (s !== '') cell.cached = { type: 'number', value: Number(s) };
            else cell.cached = { type: 'string', value: '' };
          }
        }
      }
      const f = child(c, 'f');
      if (f) {
        const ft = f.attrs.t ?? 'normal';
        const ftext = f.text;
        if (ft === 'shared') {
          cell.formulaKind = 'shared';
          const si = f.attrs.si ?? '';
          if (f.attrs.ref !== undefined && ftext.trim() !== '') {
            sharedMasters.set(si, { formula: ftext, row: rowNum, col: colNum });
            cell.formula = ftext;
          } else {
            pendingShared.push(cell);
            sharedSi.set(cell, si);
          }
        } else if (ft === 'array') {
          cell.formulaKind = 'array';
          cell.formula = ftext;
          cell.formulaRef = f.attrs.ref ?? formatCell(rowNum, colNum);
          if (c.attrs.cm !== undefined) cell.dynamicArray = true;
          arrays.push({ master: cell, area: parseArea(cell.formulaRef), kind: 'array' });
        } else if (ft === 'dataTable') {
          cell.formulaKind = 'dataTable';
          const r1 = f.attrs.r1 ?? '';
          const r2 = f.attrs.r2 ?? '';
          cell.formula = `TABLE(${f.attrs.dtr === '1' || f.attrs.dt2D === '1' ? r1 : ''},${f.attrs.dt2D === '1' ? r2 : f.attrs.dtr === '1' ? '' : r1})`;
          cell.formulaRef = f.attrs.ref ?? formatCell(rowNum, colNum);
          arrays.push({ master: cell, area: parseArea(cell.formulaRef), kind: 'dataTable' });
        } else if (ftext.trim() !== '') {
          cell.formulaKind = 'normal';
          cell.formula = ftext;
        }
      }
      sheet.cells.set(rk(rowNum, colNum), cell);
    }
  }
  for (const cell of pendingShared) {
    const master = sharedMasters.get(sharedSi.get(cell)!);
    if (!master) { cell.orphanShared = true; continue; }
    try {
      cell.formula = shiftFormula(master.formula, cell.row - master.row, cell.col - master.col);
    } catch {
      cell.formula = master.formula;
    }
  }
  for (const a of arrays) {
    const masterKey = formatCell(a.master.row, a.master.col);
    for (let r = a.area.r1; r <= a.area.r2; r++) {
      for (let c = a.area.c1; c <= a.area.c2; c++) {
        if (r === a.master.row && c === a.master.col) continue;
        const cell = sheet.cells.get(rk(r, c));
        if (cell && !cell.formula) {
          cell.inArrayOf = masterKey;
          if (a.kind === 'dataTable') {
            cell.formulaKind = 'dataTable';
            cell.formula = a.master.formula;
          }
        }
      }
    }
  }
}

const truthy = (v: string | undefined, dflt = false) => (v === undefined ? dflt : /^(1|true)$/i.test(v));

function readLayout(ws: XmlElement, out: RawLayout): void {
  for (const cols of children(ws, 'cols')) {
    for (const c of children(cols, 'col')) {
      const min = Number(c.attrs.min), max = Number(c.attrs.max);
      if (!Number.isFinite(min) || !Number.isFinite(max)) continue;
      out.cols.push({
        min, max: Math.min(max, 16384),
        width: c.attrs.width !== undefined && Number.isFinite(Number(c.attrs.width)) ? Number(c.attrs.width) : undefined,
        hidden: truthy(c.attrs.hidden),
        style: c.attrs.style !== undefined ? Number(c.attrs.style) : undefined,
      });
    }
  }
  for (const m of children(child(ws, 'mergeCells'), 'mergeCell')) if (m.attrs.ref) out.merges.push(m.attrs.ref);
  const view = children(child(ws, 'sheetViews'), 'sheetView')[0];
  if (view) {
    out.showGridLines = truthy(view.attrs.showGridLines, true);
    const pane = child(view, 'pane');
    if (pane) out.pane = { xSplit: Number(pane.attrs.xSplit ?? 0) || 0, ySplit: Number(pane.attrs.ySplit ?? 0) || 0, state: pane.attrs.state ?? 'split', topLeftCell: pane.attrs.topLeftCell };
  }
  const pr = child(ws, 'sheetPr');
  const tab = child(pr, 'tabColor');
  if (tab) out.tabColor = tab;
  const fmt = child(ws, 'sheetFormatPr');
  if (fmt) {
    const num = (v: string | undefined) => (v !== undefined && Number.isFinite(Number(v)) ? Number(v) : undefined);
    out.baseColWidth = num(fmt.attrs.baseColWidth);
    out.defaultColWidth = num(fmt.attrs.defaultColWidth);
    out.defaultRowHeight = num(fmt.attrs.defaultRowHeight);
  }
  out.hasDrawing = !!child(ws, 'drawing');
  out.hasLegacyDrawing = !!child(ws, 'legacyDrawing');
  out.conditional = children(ws, 'conditionalFormatting');
  for (const ext of children(child(ws, 'extLst'), 'ext')) for (const cf of children(child(ext, 'conditionalFormattings'), 'conditionalFormatting')) out.conditionalX14.push(cf);
}

export function rawCell(sheet: RawSheet, ref: string): RawCell | undefined {
  const { row, col } = parseCell(ref);
  return sheet.cells.get(rk(row, col));
}

export function rawCellAt(sheet: RawSheet, row: number, col: number): RawCell | undefined {
  return sheet.cells.get(rk(row, col));
}

/** Counts of cells with a cached <v> value and formula cells, for verification. */
export function cachedValueStats(wb: RawWorkbook) {
  return wb.sheets.map((s) => {
    let cachedV = 0, inline = 0, formulas = 0;
    for (const c of s.cells.values()) {
      if (c.hasV) cachedV++;
      if (c.t === 'inlineStr' && !c.hasV && c.cached) inline++;
      if (c.formula) formulas++;
    }
    return { sheet: s.name, cachedV, inline, formulas, rawV: s.rawValueElementCount };
  });
}

export { colToNum, cellKey };
